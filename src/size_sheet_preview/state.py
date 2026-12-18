from __future__ import annotations

from dataclasses import dataclass
import json
from pathlib import Path
import sqlite3
import threading
from typing import Any, Protocol

from .models import CellChange, ExtractedSheet, ScanItem, SnapshotDiff


@dataclass(frozen=True)
class StoredSnapshot:
    content_hash: str
    used_range: str
    cells: dict[str, str]
    merge_count: int
    image_count: int


class StateStore(Protocol):
    def close(self) -> None: ...

    def begin_run(self, run_id: str, started_at: str) -> None: ...

    def finish_run(
        self,
        run_id: str,
        finished_at: str,
        inventory_count: int,
        excluded_count: int,
        *,
        error_message: str = "",
    ) -> None: ...

    def latest(
        self, source_token: str, style_no: str | None = None
    ) -> StoredSnapshot | None: ...

    def latest_synced(
        self, source_token: str, style_no: str | None = None
    ) -> StoredSnapshot | None: ...

    def compare(
        self,
        previous: StoredSnapshot | None,
        current: ExtractedSheet,
    ) -> tuple[str, SnapshotDiff]: ...

    def save_item(self, run_id: str, created_at: str, item: ScanItem) -> None: ...

    def mark_synced(
        self,
        run_id: str,
        synced_at: str,
        item: ScanItem,
        *,
        target_token: str,
        target_name: str,
        target_revision: str = "",
    ) -> None: ...

    def run_summary(self, run_id: str) -> dict[str, Any] | None: ...


def compare_snapshots(
    previous: StoredSnapshot | None,
    current: ExtractedSheet,
) -> tuple[str, SnapshotDiff]:
    if previous is None:
        changes = [
            CellChange(coordinate=coordinate, old_value=None, new_value=value, change_type="added")
            for coordinate, value in sorted(current.cells.items())
        ]
        return "新增", SnapshotDiff(
            added_count=len(changes),
            changes=changes,
            new_used_range=current.used_range,
            new_merge_count=current.merged_cells_count,
            new_image_count=current.image_count,
        )
    old_cells = previous.cells
    new_cells = current.cells
    changes: list[CellChange] = []
    added = removed = changed = 0
    for coordinate in sorted(set(old_cells) | set(new_cells)):
        old_value = old_cells.get(coordinate)
        new_value = new_cells.get(coordinate)
        if old_value == new_value:
            continue
        if old_value is None:
            change_type = "added"
            added += 1
        elif new_value is None:
            change_type = "removed"
            removed += 1
        else:
            change_type = "changed"
            changed += 1
        changes.append(CellChange(coordinate, old_value, new_value, change_type))
    metadata_changed = (
        previous.used_range != current.used_range
        or previous.merge_count != current.merged_cells_count
        or previous.image_count != current.image_count
    )
    action = "无变化" if previous.content_hash == current.content_hash and not metadata_changed else "更新"
    return action, SnapshotDiff(
        added_count=added,
        removed_count=removed,
        changed_count=changed,
        changes=changes,
        old_used_range=previous.used_range,
        new_used_range=current.used_range,
        old_merge_count=previous.merge_count,
        new_merge_count=current.merged_cells_count,
        old_image_count=previous.image_count,
        new_image_count=current.image_count,
    )


class SnapshotStore:
    def __init__(self, path: Path) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        self.connection = sqlite3.connect(path, check_same_thread=False)
        self.lock = threading.RLock()
        self.connection.row_factory = sqlite3.Row
        self.connection.execute("PRAGMA journal_mode=WAL")
        self._migrate()

    def close(self) -> None:
        with self.lock:
            self.connection.close()

    _SYNC_STATES_COLUMNS = """
                source_token TEXT NOT NULL,
                run_id TEXT NOT NULL,
                source_type TEXT NOT NULL,
                source_name TEXT NOT NULL,
                source_url TEXT NOT NULL,
                source_revision TEXT NOT NULL,
                source_modified_time TEXT NOT NULL,
                style_no TEXT NOT NULL,
                alias TEXT NOT NULL,
                department TEXT NOT NULL,
                boundary_row INTEGER NOT NULL,
                used_range TEXT NOT NULL,
                content_hash TEXT NOT NULL,
                cells_json TEXT NOT NULL,
                merge_count INTEGER NOT NULL,
                image_count INTEGER NOT NULL,
                target_token TEXT NOT NULL,
                target_name TEXT NOT NULL,
                target_revision TEXT NOT NULL,
                synced_at TEXT NOT NULL,
                PRIMARY KEY (source_token, style_no)
    """

    def _migrate(self) -> None:
        self.connection.executescript(
            """
            CREATE TABLE IF NOT EXISTS scan_runs (
                run_id TEXT PRIMARY KEY,
                started_at TEXT NOT NULL,
                finished_at TEXT,
                status TEXT NOT NULL,
                inventory_count INTEGER NOT NULL DEFAULT 0,
                excluded_count INTEGER NOT NULL DEFAULT 0,
                error_message TEXT NOT NULL DEFAULT ''
            );

            CREATE TABLE IF NOT EXISTS source_snapshots (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                run_id TEXT NOT NULL,
                source_token TEXT NOT NULL,
                source_type TEXT NOT NULL,
                source_name TEXT NOT NULL,
                source_url TEXT NOT NULL,
                source_revision TEXT NOT NULL,
                source_modified_time TEXT NOT NULL,
                style_no TEXT NOT NULL,
                alias TEXT NOT NULL,
                department TEXT NOT NULL,
                boundary_row INTEGER NOT NULL,
                used_range TEXT NOT NULL,
                content_hash TEXT NOT NULL,
                cells_json TEXT NOT NULL,
                merge_count INTEGER NOT NULL,
                image_count INTEGER NOT NULL,
                action TEXT NOT NULL,
                review_status TEXT NOT NULL,
                reason TEXT NOT NULL,
                created_at TEXT NOT NULL,
                FOREIGN KEY(run_id) REFERENCES scan_runs(run_id)
            );

            CREATE INDEX IF NOT EXISTS idx_snapshot_source
                ON source_snapshots(source_token, id DESC);
            CREATE INDEX IF NOT EXISTS idx_snapshot_style
                ON source_snapshots(style_no, id DESC);
            """
        )
        exists = self.connection.execute(
            "SELECT 1 FROM sqlite_master WHERE type='table' AND name='sync_states'"
        ).fetchone()
        if not exists:
            self.connection.execute(
                f"CREATE TABLE sync_states ({self._SYNC_STATES_COLUMNS})"
            )
        else:
            info = self.connection.execute("PRAGMA table_info(sync_states)").fetchall()
            pk_columns = [
                str(row["name"])
                for row in sorted(
                    (row for row in info if int(row["pk"]) > 0),
                    key=lambda row: int(row["pk"]),
                )
            ]
            if pk_columns == ["source_token"]:
                # Upgrade an existing local SQLite state database in place,
                # preserving every legacy row as its own (source, style) key.
                with self.connection:
                    self.connection.execute("BEGIN IMMEDIATE")
                    self.connection.execute(
                        "DROP TABLE IF EXISTS sync_states_legacy_source_only"
                    )
                    self.connection.execute(
                        "ALTER TABLE sync_states RENAME TO sync_states_legacy_source_only"
                    )
                    self.connection.execute(
                        f"CREATE TABLE sync_states ({self._SYNC_STATES_COLUMNS})"
                    )
                    self.connection.execute(
                        """
                        INSERT OR REPLACE INTO sync_states(
                            source_token, run_id, source_type, source_name, source_url,
                            source_revision, source_modified_time, style_no, alias,
                            department, boundary_row, used_range, content_hash,
                            cells_json, merge_count, image_count, target_token,
                            target_name, target_revision, synced_at
                        )
                        SELECT source_token, run_id, source_type, source_name, source_url,
                               source_revision, source_modified_time, style_no, alias,
                               department, boundary_row, used_range, content_hash,
                               cells_json, merge_count, image_count, target_token,
                               target_name, target_revision, synced_at
                          FROM sync_states_legacy_source_only
                        """
                    )
                    self.connection.execute(
                        "DROP TABLE sync_states_legacy_source_only"
                    )
            elif pk_columns != ["source_token", "style_no"]:
                raise ValueError(
                    "Unsupported sync_states primary key schema: "
                    + ",".join(pk_columns)
                )
        self.connection.execute(
            "CREATE INDEX IF NOT EXISTS idx_sync_state_style ON sync_states(style_no)"
        )
        self.connection.commit()

    def begin_run(self, run_id: str, started_at: str) -> None:
        self.connection.execute(
            "INSERT INTO scan_runs(run_id, started_at, status) VALUES (?, ?, 'running')",
            (run_id, started_at),
        )
        self.connection.commit()

    def finish_run(
        self,
        run_id: str,
        finished_at: str,
        inventory_count: int,
        excluded_count: int,
        *,
        error_message: str = "",
    ) -> None:
        status = "failed" if error_message else "succeeded"
        self.connection.execute(
            """
            UPDATE scan_runs
               SET finished_at=?, status=?, inventory_count=?, excluded_count=?, error_message=?
             WHERE run_id=?
            """,
            (finished_at, status, inventory_count, excluded_count, error_message, run_id),
        )
        self.connection.commit()

    def latest(
        self, source_token: str, style_no: str | None = None
    ) -> StoredSnapshot | None:
        query = """
                SELECT content_hash, used_range, cells_json, merge_count, image_count
                  FROM source_snapshots AS snapshot
                  JOIN scan_runs AS run ON run.run_id = snapshot.run_id
                 WHERE snapshot.source_token=?
                   AND run.status='succeeded'
        """
        params: list[object] = [source_token]
        if style_no is not None:
            query += " AND snapshot.style_no=?"
            params.append(style_no)
        query += " ORDER BY snapshot.id DESC LIMIT 1"
        with self.lock:
            row = self.connection.execute(query, tuple(params)).fetchone()
        return self._stored_snapshot(row)

    def latest_synced(
        self, source_token: str, style_no: str | None = None
    ) -> StoredSnapshot | None:
        query = """
                SELECT content_hash, used_range, cells_json, merge_count, image_count
                  FROM sync_states
                 WHERE source_token=?
        """
        params: list[object] = [source_token]
        if style_no is not None:
            query += " AND style_no=?"
            params.append(style_no)
        query += " ORDER BY synced_at DESC LIMIT 1"
        with self.lock:
            row = self.connection.execute(query, tuple(params)).fetchone()
        return self._stored_snapshot(row)

    @staticmethod
    def _stored_snapshot(row: sqlite3.Row | None) -> StoredSnapshot | None:
        if row is None:
            return None
        return StoredSnapshot(
            content_hash=str(row["content_hash"]),
            used_range=str(row["used_range"]),
            cells={str(k): str(v) for k, v in json.loads(row["cells_json"]).items()},
            merge_count=int(row["merge_count"]),
            image_count=int(row["image_count"]),
        )

    def compare(self, previous: StoredSnapshot | None, current: ExtractedSheet) -> tuple[str, SnapshotDiff]:
        return compare_snapshots(previous, current)

    def save_item(self, run_id: str, created_at: str, item: ScanItem) -> None:
        if item.extracted is None:
            return
        source = item.source
        extracted = item.extracted
        with self.lock:
            self.connection.execute(
                """
                INSERT INTO source_snapshots(
                    run_id, source_token, source_type, source_name, source_url,
                    source_revision, source_modified_time, style_no, alias, department,
                    boundary_row, used_range, content_hash, cells_json, merge_count,
                    image_count, action, review_status, reason, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    run_id,
                    source.token,
                    source.item_type,
                    source.name,
                    source.url,
                    extracted.revision,
                    source.modified_time,
                    extracted.style_no,
                    extracted.alias,
                    item.department,
                    extracted.boundary_row,
                    extracted.used_range,
                    extracted.content_hash,
                    json.dumps(extracted.cells, ensure_ascii=False, sort_keys=True),
                    extracted.merged_cells_count,
                    extracted.image_count,
                    item.action,
                    item.status,
                    item.reason,
                    created_at,
                ),
            )
            self.connection.commit()

    def mark_synced(
        self,
        run_id: str,
        synced_at: str,
        item: ScanItem,
        *,
        target_token: str,
        target_name: str,
        target_revision: str = "",
    ) -> None:
        if item.extracted is None:
            raise ValueError("Cannot mark an item without extracted sheet data as synced")
        source = item.source
        extracted = item.extracted
        with self.lock:
            self.connection.execute(
                """
                INSERT INTO sync_states(
                    source_token, run_id, source_type, source_name, source_url,
                    source_revision, source_modified_time, style_no, alias, department,
                    boundary_row, used_range, content_hash, cells_json, merge_count,
                    image_count, target_token, target_name, target_revision, synced_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(source_token, style_no) DO UPDATE SET
                    run_id=excluded.run_id,
                    source_type=excluded.source_type,
                    source_name=excluded.source_name,
                    source_url=excluded.source_url,
                    source_revision=excluded.source_revision,
                    source_modified_time=excluded.source_modified_time,
                    style_no=excluded.style_no,
                    alias=excluded.alias,
                    department=excluded.department,
                    boundary_row=excluded.boundary_row,
                    used_range=excluded.used_range,
                    content_hash=excluded.content_hash,
                    cells_json=excluded.cells_json,
                    merge_count=excluded.merge_count,
                    image_count=excluded.image_count,
                    target_token=excluded.target_token,
                    target_name=excluded.target_name,
                    target_revision=excluded.target_revision,
                    synced_at=excluded.synced_at
                """,
                (
                    source.token,
                    run_id,
                    source.item_type,
                    source.name,
                    source.url,
                    extracted.revision,
                    source.modified_time,
                    extracted.style_no,
                    extracted.alias,
                    item.department,
                    extracted.boundary_row,
                    extracted.used_range,
                    extracted.content_hash,
                    json.dumps(extracted.cells, ensure_ascii=False, sort_keys=True),
                    extracted.merged_cells_count,
                    extracted.image_count,
                    target_token,
                    target_name,
                    target_revision,
                    synced_at,
                ),
            )
            self.connection.commit()

    def run_summary(self, run_id: str) -> dict[str, Any] | None:
        row = self.connection.execute("SELECT * FROM scan_runs WHERE run_id=?", (run_id,)).fetchone()
        return dict(row) if row else None

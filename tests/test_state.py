from __future__ import annotations

from pathlib import Path
import sqlite3
import tempfile
import unittest

from size_sheet_preview.models import DriveItem, ExtractedSheet, ScanItem
from size_sheet_preview.state import SnapshotStore, StoredSnapshot


def sheet(
    cells: dict[str, str], content_hash: str = "hash", style_no: str = "YP639"
) -> ExtractedSheet:
    return ExtractedSheet(
        alias="尺寸&工艺",
        style_no=style_no,
        boundary_row=4,
        copy_range="A1:B3",
        used_range="A1:B3",
        rows=[],
        cells=cells,
        revision="1",
        merged_cells_count=2,
        image_count=1,
        content_hash=content_hash,
    )


class StateTests(unittest.TestCase):
    def test_diff_counts_added_removed_and_changed_cells(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            store = SnapshotStore(Path(directory) / "state.sqlite3")
            try:
                previous = StoredSnapshot("old", "A1:B3", {"A1": "款号", "B1": "OLD", "A2": "删"}, 1, 0)
                action, diff = store.compare(previous, sheet({"A1": "款号", "B1": "NEW", "B2": "加"}, "new"))
            finally:
                store.close()
        self.assertEqual(action, "更新")
        self.assertEqual((diff.added_count, diff.removed_count, diff.changed_count), (1, 1, 1))

    def test_latest_synced_does_not_advance_when_only_observation_changes(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            store = SnapshotStore(Path(directory) / "state.sqlite3")
            source = DriveItem(
                token="source-1",
                name="YP639生产工艺单",
                item_type="sheet",
                url="https://example.test/source-1",
                parent_token="parent",
                path="26AW/女装",
                season="26AW",
                category="女装",
            )
            first = ScanItem(source=source, action="新增", status="pending_review", extracted=sheet({"A1": "A"}, "a"))
            second = ScanItem(source=source, action="更新", status="pending_review", extracted=sheet({"A1": "B"}, "b"))
            try:
                store.begin_run("run-1", "2026-07-20T10:00:00+08:00")
                store.save_item("run-1", "2026-07-20T10:00:01+08:00", first)
                store.finish_run("run-1", "2026-07-20T10:00:01+08:00", 1, 0)
                store.mark_synced(
                    "run-1",
                    "2026-07-20T10:00:02+08:00",
                    first,
                    target_token="target-1",
                    target_name="YP639尺寸表20260720",
                )
                store.begin_run("run-2", "2026-07-20T11:00:00+08:00")
                store.save_item("run-2", "2026-07-20T11:00:01+08:00", second)
                store.finish_run("run-2", "2026-07-20T11:00:01+08:00", 1, 0)
                observed = store.latest("source-1")
                synced = store.latest_synced("source-1")
            finally:
                store.close()
        self.assertEqual(observed.content_hash, "b")
        self.assertEqual(synced.content_hash, "a")

    def test_failed_run_is_not_used_as_observation_baseline(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            store = SnapshotStore(Path(directory) / "state.sqlite3")
            source = DriveItem(
                token="source-1",
                name="YP639生产工艺单",
                item_type="sheet",
                url="https://example.test/source-1",
                parent_token="parent",
                path="26AW/女装",
                season="26AW",
                category="女装",
            )
            item = ScanItem(source=source, action="新增", status="pending_review", extracted=sheet({"A1": "A"}, "a"))
            try:
                store.begin_run("run-failed", "2026-07-20T10:00:00+08:00")
                store.save_item("run-failed", "2026-07-20T10:00:01+08:00", item)
                store.finish_run(
                    "run-failed",
                    "2026-07-20T10:00:02+08:00",
                    1,
                    0,
                    error_message="飞书接口超时",
                )
                latest = store.latest("source-1")
            finally:
                store.close()
        self.assertIsNone(latest)


    def test_per_style_observations_and_sync_states_do_not_overwrite_each_other(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            store = SnapshotStore(Path(directory) / "state.sqlite3")
            source = DriveItem(
                token="source-1",
                name="YSW409-YSW416-YSW418生产工艺单",
                item_type="sheet",
                url="https://example.test/source-1",
                parent_token="parent",
                path="27SS/童装",
                season="27SS",
                category="童装",
            )
            item409 = ScanItem(
                source=source,
                action="新增",
                status="pending_review",
                extracted=sheet({"A1": "款号", "B1": "YSW409"}, "a", "YSW409"),
            )
            item416 = ScanItem(
                source=source,
                action="新增",
                status="pending_review",
                extracted=sheet({"A1": "款号", "B1": "YSW416"}, "b", "YSW416"),
            )
            try:
                store.begin_run("run-1", "2026-12-16T10:00:00+08:00")
                store.save_item("run-1", "2026-12-16T10:00:01+08:00", item409)
                store.save_item("run-1", "2026-12-16T10:00:02+08:00", item416)
                store.finish_run("run-1", "2026-12-16T10:00:03+08:00", 1, 0)
                store.mark_synced(
                    "run-1",
                    "2026-12-16T10:00:04+08:00",
                    item409,
                    target_token="target-409",
                    target_name="YSW409尺寸表20261216",
                )
                store.mark_synced(
                    "run-1",
                    "2026-12-16T10:00:05+08:00",
                    item416,
                    target_token="target-416",
                    target_name="YSW416尺寸表20261216",
                )
                observed409 = store.latest(source.token, "YSW409")
                observed416 = store.latest(source.token, "YSW416")
                synced409 = store.latest_synced(source.token, "YSW409")
                synced416 = store.latest_synced(source.token, "YSW416")
                self.assertIsNone(store.latest(source.token, "YSW418"))
                self.assertIsNone(store.latest_synced(source.token, "YSW418"))

                # Updating one style must not touch its sibling.
                item409_next = ScanItem(
                    source=source,
                    action="更新",
                    status="pending_review",
                    extracted=sheet({"A1": "款号", "B1": "YSW409"}, "a2", "YSW409"),
                )
                store.mark_synced(
                    "run-1",
                    "2026-12-16T11:00:00+08:00",
                    item409_next,
                    target_token="target-409-v2",
                    target_name="YSW409尺寸表20261216-v2",
                )
                synced409_again = store.latest_synced(source.token, "YSW409")
                synced416_again = store.latest_synced(source.token, "YSW416")
                rows = store.connection.execute(
                    "SELECT source_token, style_no, target_token FROM sync_states ORDER BY style_no"
                ).fetchall()
                synced_all = store.latest_synced(source.token)
            finally:
                store.close()
        self.assertEqual(observed409.content_hash, "a")
        self.assertEqual(observed416.content_hash, "b")
        self.assertEqual(synced409.content_hash, "a")
        self.assertEqual(synced416.content_hash, "b")
        self.assertEqual(synced409_again.content_hash, "a2")
        self.assertEqual(synced416_again.content_hash, "b")
        self.assertEqual(
            [tuple(row) for row in rows],
            [
                ("source-1", "YSW409", "target-409-v2"),
                ("source-1", "YSW416", "target-416"),
            ],
        )
        # Without a style filter the newest synced row wins (YSW409's v2).
        self.assertEqual(synced_all.content_hash, "a2")

    def test_legacy_source_only_sync_states_table_is_migrated_in_place(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "legacy.sqlite3"
            connection = sqlite3.connect(path)
            connection.executescript(
                """
                CREATE TABLE sync_states (
                    source_token TEXT PRIMARY KEY,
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
                    synced_at TEXT NOT NULL
                );
                INSERT INTO sync_states VALUES (
                    'source-1', 'legacy-run', 'sheet', 'YP639生产工艺单',
                    'https://example.test/source-1', '1', '', 'YP639',
                    '尺寸&工艺', '女装', 4, 'A1:B3', 'legacy-hash',
                    '{"A1": "旧数据", "B1": "YP639"}', 2, 1,
                    'legacy-target', 'YP639尺寸表20260720', '', '2026-07-20T10:00:00+08:00'
                );
                """
            )
            connection.commit()
            connection.close()

            store = SnapshotStore(path)
            try:
                fields = store.connection.execute(
                    "PRAGMA table_info(sync_states)"
                ).fetchall()
                pk_columns = [
                    str(row["name"])
                    for row in sorted(
                        (row for row in fields if int(row["pk"]) > 0),
                        key=lambda row: int(row["pk"]),
                    )
                ]
                migrated = store.latest_synced("source-1", "YP639")
                migrated_by_source = store.latest_synced("source-1")
                target = store.connection.execute(
                    "SELECT target_token, style_no FROM sync_states"
                ).fetchone()
                legacy_table = store.connection.execute(
                    "SELECT 1 FROM sqlite_master WHERE type='table' AND name='sync_states_legacy_source_only'"
                ).fetchone()
            finally:
                store.close()

        self.assertEqual(pk_columns, ["source_token", "style_no"])
        self.assertEqual(migrated.content_hash, "legacy-hash")
        self.assertEqual(migrated.cells["B1"], "YP639")
        self.assertEqual(migrated_by_source.content_hash, "legacy-hash")
        self.assertEqual(tuple(target), ("legacy-target", "YP639"))
        self.assertIsNone(legacy_table)


if __name__ == "__main__":
    unittest.main()

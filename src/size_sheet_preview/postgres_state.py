from __future__ import annotations

import json
import threading
from typing import Any

from .models import ExtractedSheet, ScanItem, SnapshotDiff
from .runtime_config import DatabaseSettings
from .state import StoredSnapshot, compare_snapshots


TABLE_SCAN_RUNS = "扫描任务记录"
TABLE_SOURCE_OBSERVATIONS = "来源扫描记录"
TABLE_SYNC_STATES = "同步状态"
TABLE_SYNC_JOBS = "同步任务记录"
TABLE_NOTIFICATION_QUEUE = "通知队列"


class PostgreSQLDependencyError(RuntimeError):
    pass


class PostgreSQLSnapshotStore:
    def __init__(self, settings: DatabaseSettings, *, initialize: bool = False) -> None:
        settings.validate_postgres()
        self.settings = settings
        self.lock = threading.RLock()
        try:
            import psycopg
            from psycopg import sql
            from psycopg.rows import dict_row
            from psycopg.types.json import Jsonb
        except ImportError as exc:
            raise PostgreSQLDependencyError(
                "缺少 PostgreSQL 驱动，请先安装项目依赖：python3 -m pip install -e ."
            ) from exc
        self.psycopg = psycopg
        self.sql = sql
        self.Jsonb = Jsonb
        self.connection = psycopg.connect(
            **settings.connection_kwargs(),
            row_factory=dict_row,
            autocommit=True,
        )
        try:
            if initialize:
                self.initialize()
        except Exception:
            self.connection.close()
            raise

    def close(self) -> None:
        with self.lock:
            self.connection.close()

    def initialize(self) -> None:
        schema = self.sql.Identifier(self.settings.schema)
        scan_runs = self._table(TABLE_SCAN_RUNS)
        observations = self._table(TABLE_SOURCE_OBSERVATIONS)
        sync_states = self._table(TABLE_SYNC_STATES)
        sync_jobs = self._table(TABLE_SYNC_JOBS)
        notification_queue = self._table(TABLE_NOTIFICATION_QUEUE)
        statements = [
            self.sql.SQL("CREATE SCHEMA IF NOT EXISTS {}").format(schema),
            self.sql.SQL(
                """
                CREATE TABLE IF NOT EXISTS {} (
                    "运行编号" TEXT PRIMARY KEY,
                    "开始时间" TIMESTAMPTZ NOT NULL,
                    "结束时间" TIMESTAMPTZ,
                    "状态" TEXT NOT NULL,
                    "盘点数量" INTEGER NOT NULL DEFAULT 0,
                    "排除数量" INTEGER NOT NULL DEFAULT 0,
                    "错误信息" TEXT NOT NULL DEFAULT ''
                )
                """
            ).format(scan_runs),
            self.sql.SQL(
                """
                CREATE TABLE IF NOT EXISTS {} (
                    "记录编号" BIGSERIAL PRIMARY KEY,
                    "运行编号" TEXT NOT NULL REFERENCES {}("运行编号"),
                    "来源标识" TEXT NOT NULL,
                    "来源类型" TEXT NOT NULL,
                    "来源名称" TEXT NOT NULL,
                    "来源链接" TEXT NOT NULL,
                    "来源版本" TEXT NOT NULL,
                    "来源修改时间" TEXT NOT NULL,
                    "款号" TEXT NOT NULL,
                    "表单名称" TEXT NOT NULL,
                    "运营部门" TEXT NOT NULL,
                    "截止行" INTEGER NOT NULL,
                    "使用区域" TEXT NOT NULL,
                    "内容哈希" TEXT NOT NULL,
                    "单元格内容" JSONB NOT NULL,
                    "合并单元格数" INTEGER NOT NULL,
                    "图片数" INTEGER NOT NULL,
                    "处理动作" TEXT NOT NULL,
                    "审核状态" TEXT NOT NULL,
                    "原因" TEXT NOT NULL,
                    "创建时间" TIMESTAMPTZ NOT NULL
                )
                """
            ).format(observations, scan_runs),
            self.sql.SQL(
                """
                CREATE INDEX IF NOT EXISTS "来源扫描记录_来源标识_索引"
                    ON {}("来源标识", "记录编号" DESC)
                """
            ).format(observations),
            self.sql.SQL(
                """
                CREATE INDEX IF NOT EXISTS "来源扫描记录_款号_索引"
                    ON {}("款号", "记录编号" DESC)
                """
            ).format(observations),
            self.sql.SQL(
                """
                CREATE TABLE IF NOT EXISTS {} (
                    "来源标识" TEXT NOT NULL,
                    "运行编号" TEXT NOT NULL,
                    "来源类型" TEXT NOT NULL,
                    "来源名称" TEXT NOT NULL,
                    "来源链接" TEXT NOT NULL,
                    "来源版本" TEXT NOT NULL,
                    "来源修改时间" TEXT NOT NULL,
                    "款号" TEXT NOT NULL,
                    "表单名称" TEXT NOT NULL,
                    "运营部门" TEXT NOT NULL,
                    "截止行" INTEGER NOT NULL,
                    "使用区域" TEXT NOT NULL,
                    "内容哈希" TEXT NOT NULL,
                    "单元格内容" JSONB NOT NULL,
                    "合并单元格数" INTEGER NOT NULL,
                    "图片数" INTEGER NOT NULL,
                    "目标标识" TEXT NOT NULL,
                    "目标名称" TEXT NOT NULL,
                    "目标版本" TEXT NOT NULL,
                    "同步时间" TIMESTAMPTZ NOT NULL,
                    PRIMARY KEY ("来源标识", "款号")
                )
                """
            ).format(sync_states),
            self.sql.SQL(
                """
                CREATE INDEX IF NOT EXISTS "同步状态_款号_索引"
                    ON {}("款号")
                """
            ).format(sync_states),
            self.sql.SQL(
                """
                CREATE TABLE IF NOT EXISTS {} (
                    "任务编号" BIGSERIAL PRIMARY KEY,
                    "运行编号" TEXT NOT NULL,
                    "来源标识" TEXT NOT NULL,
                    "目标标识" TEXT NOT NULL DEFAULT '',
                    "目标名称" TEXT NOT NULL DEFAULT '',
                    "状态" TEXT NOT NULL,
                    "错误信息" TEXT NOT NULL DEFAULT '',
                    "开始时间" TIMESTAMPTZ NOT NULL,
                    "结束时间" TIMESTAMPTZ
                )
                """
            ).format(sync_jobs),
            self.sql.SQL(
                """
                CREATE TABLE IF NOT EXISTS {} (
                    "通知编号" BIGSERIAL PRIMARY KEY,
                    "幂等键" TEXT NOT NULL UNIQUE,
                    "用户标识" TEXT NOT NULL,
                    "用户名称" TEXT NOT NULL,
                    "运营部门" TEXT NOT NULL DEFAULT '',
                    "款号" TEXT NOT NULL,
                    "目标标识" TEXT NOT NULL,
                    "文件名称" TEXT NOT NULL,
                    "文件链接" TEXT NOT NULL,
                    "文件路径" TEXT NOT NULL,
                    "来源清单" TEXT NOT NULL,
                    "状态" TEXT NOT NULL DEFAULT 'pending',
                    "重试次数" INTEGER NOT NULL DEFAULT 0,
                    "创建时间" TIMESTAMPTZ NOT NULL,
                    "最后尝试时间" TIMESTAMPTZ,
                    "发送时间" TIMESTAMPTZ,
                    "错误信息" TEXT NOT NULL DEFAULT ''
                )
                """
            ).format(notification_queue),
            self.sql.SQL(
                """
                CREATE INDEX IF NOT EXISTS "通知队列_待发送_索引"
                    ON {}("状态", "创建时间", "通知编号")
                """
            ).format(notification_queue),
            self.sql.SQL(
                'ALTER TABLE {} ADD COLUMN IF NOT EXISTS "用户名称" TEXT NOT NULL DEFAULT \'\''
            ).format(notification_queue),
            self.sql.SQL(
                'ALTER TABLE {} ADD COLUMN IF NOT EXISTS "文件路径" TEXT NOT NULL DEFAULT \'\''
            ).format(notification_queue),
        ]
        with self.lock, self.connection.transaction():
            with self.connection.cursor() as cursor:
                for statement in statements:
                    cursor.execute(statement)

    def health(self) -> dict[str, Any]:
        with self.lock:
            with self.connection.cursor() as cursor:
                cursor.execute(
                    """
                    SELECT current_database() AS database_name,
                           current_user AS database_user,
                           current_setting('server_version') AS server_version
                    """
                )
                result = dict(cursor.fetchone())
                cursor.execute(
                    """
                    SELECT EXISTS(
                        SELECT 1
                          FROM information_schema.tables
                         WHERE table_schema = %s
                           AND table_name = %s
                    ) AS initialized
                    """,
                    (self.settings.schema, TABLE_SCAN_RUNS),
                )
                result["initialized"] = bool(cursor.fetchone()["initialized"])
                result["schema"] = self.settings.schema
                return result

    def begin_run(self, run_id: str, started_at: str) -> None:
        query = self.sql.SQL(
            'INSERT INTO {} ("运行编号", "开始时间", "状态") VALUES (%s, %s, \'running\')'
        ).format(self._table(TABLE_SCAN_RUNS))
        self._execute(query, (run_id, started_at))

    def finish_run(
        self,
        run_id: str,
        finished_at: str,
        inventory_count: int,
        excluded_count: int,
        *,
        error_message: str = "",
    ) -> None:
        query = self.sql.SQL(
            """
            UPDATE {}
               SET "结束时间"=%s,
                   "状态"=%s,
                   "盘点数量"=%s,
                   "排除数量"=%s,
                   "错误信息"=%s
             WHERE "运行编号"=%s
            """
        ).format(self._table(TABLE_SCAN_RUNS))
        self._execute(
            query,
            (
                finished_at,
                "failed" if error_message else "succeeded",
                inventory_count,
                excluded_count,
                error_message,
                run_id,
            ),
        )

    def latest(
        self, source_token: str, style_no: str | None = None
    ) -> StoredSnapshot | None:
        style_clause = ' AND observation."款号"=%s' if style_no is not None else ""
        query = self.sql.SQL(
            f"""
            SELECT observation."内容哈希" AS content_hash,
                   observation."使用区域" AS used_range,
                   observation."单元格内容" AS cells,
                   observation."合并单元格数" AS merge_count,
                   observation."图片数" AS image_count
              FROM {{}} AS observation
              JOIN {{}} AS run ON run."运行编号" = observation."运行编号"
             WHERE observation."来源标识"=%s{style_clause}
               AND run."状态"='succeeded'
             ORDER BY observation."记录编号" DESC
             LIMIT 1
            """
        ).format(
            self._table(TABLE_SOURCE_OBSERVATIONS),
            self._table(TABLE_SCAN_RUNS),
        )
        params: tuple[Any, ...] = (
            (source_token, style_no) if style_no is not None else (source_token,)
        )
        return self._fetch_snapshot(query, params)

    def latest_synced(
        self, source_token: str, style_no: str | None = None
    ) -> StoredSnapshot | None:
        style_clause = ' AND "款号"=%s' if style_no is not None else ""
        query = self.sql.SQL(
            f"""
            SELECT "内容哈希" AS content_hash,
                   "使用区域" AS used_range,
                   "单元格内容" AS cells,
                   "合并单元格数" AS merge_count,
                   "图片数" AS image_count
              FROM {{}}
             WHERE "来源标识"=%s{style_clause}
             ORDER BY "同步时间" DESC
             LIMIT 1
            """
        ).format(self._table(TABLE_SYNC_STATES))
        params: tuple[Any, ...] = (
            (source_token, style_no) if style_no is not None else (source_token,)
        )
        return self._fetch_snapshot(query, params)

    def compare(
        self,
        previous: StoredSnapshot | None,
        current: ExtractedSheet,
    ) -> tuple[str, SnapshotDiff]:
        return compare_snapshots(previous, current)

    def save_item(self, run_id: str, created_at: str, item: ScanItem) -> None:
        if item.extracted is None:
            return
        source = item.source
        extracted = item.extracted
        query = self.sql.SQL(
            """
            INSERT INTO {}(
                "运行编号", "来源标识", "来源类型", "来源名称", "来源链接",
                "来源版本", "来源修改时间", "款号", "表单名称", "运营部门",
                "截止行", "使用区域", "内容哈希", "单元格内容", "合并单元格数",
                "图片数", "处理动作", "审核状态", "原因", "创建时间"
            ) VALUES (
                %s, %s, %s, %s, %s, %s, %s, %s, %s, %s,
                %s, %s, %s, %s, %s, %s, %s, %s, %s, %s
            )
            """
        ).format(self._table(TABLE_SOURCE_OBSERVATIONS))
        self._execute(
            query,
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
                self.Jsonb(extracted.cells),
                extracted.merged_cells_count,
                extracted.image_count,
                item.action,
                item.status,
                item.reason,
                created_at,
            ),
        )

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
        query = self.sql.SQL(
            """
            INSERT INTO {}(
                "来源标识", "运行编号", "来源类型", "来源名称", "来源链接",
                "来源版本", "来源修改时间", "款号", "表单名称", "运营部门",
                "截止行", "使用区域", "内容哈希", "单元格内容", "合并单元格数",
                "图片数", "目标标识", "目标名称", "目标版本", "同步时间"
            ) VALUES (
                %s, %s, %s, %s, %s, %s, %s, %s, %s, %s,
                %s, %s, %s, %s, %s, %s, %s, %s, %s, %s
            )
            ON CONFLICT("来源标识", "款号") DO UPDATE SET
                "运行编号"=EXCLUDED."运行编号",
                "来源类型"=EXCLUDED."来源类型",
                "来源名称"=EXCLUDED."来源名称",
                "来源链接"=EXCLUDED."来源链接",
                "来源版本"=EXCLUDED."来源版本",
                "来源修改时间"=EXCLUDED."来源修改时间",
                "款号"=EXCLUDED."款号",
                "表单名称"=EXCLUDED."表单名称",
                "运营部门"=EXCLUDED."运营部门",
                "截止行"=EXCLUDED."截止行",
                "使用区域"=EXCLUDED."使用区域",
                "内容哈希"=EXCLUDED."内容哈希",
                "单元格内容"=EXCLUDED."单元格内容",
                "合并单元格数"=EXCLUDED."合并单元格数",
                "图片数"=EXCLUDED."图片数",
                "目标标识"=EXCLUDED."目标标识",
                "目标名称"=EXCLUDED."目标名称",
                "目标版本"=EXCLUDED."目标版本",
                "同步时间"=EXCLUDED."同步时间"
            """
        ).format(self._table(TABLE_SYNC_STATES))
        self._execute(
            query,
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
                self.Jsonb(extracted.cells),
                extracted.merged_cells_count,
                extracted.image_count,
                target_token,
                target_name,
                target_revision,
                synced_at,
            ),
        )

    def run_summary(self, run_id: str) -> dict[str, Any] | None:
        query = self.sql.SQL('SELECT * FROM {} WHERE "运行编号"=%s').format(
            self._table(TABLE_SCAN_RUNS)
        )
        with self.lock:
            with self.connection.cursor() as cursor:
                cursor.execute(query, (run_id,))
                row = cursor.fetchone()
                return dict(row) if row else None

    def enqueue_notification(
        self,
        *,
        idempotency_key: str,
        user_id: str,
        user_name: str,
        department: str,
        style_no: str,
        target_token: str,
        target_name: str,
        target_url: str,
        target_path: str,
        source_manifest: str,
        created_at: str,
    ) -> bool:
        query = self.sql.SQL(
            """
            INSERT INTO {}(
                "幂等键", "用户标识", "用户名称", "运营部门", "款号", "目标标识",
                "文件名称", "文件链接", "文件路径", "来源清单", "创建时间"
            ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
            ON CONFLICT("幂等键") DO NOTHING
            RETURNING "通知编号"
            """
        ).format(self._table(TABLE_NOTIFICATION_QUEUE))
        with self.lock, self.connection.transaction():
            with self.connection.cursor() as cursor:
                cursor.execute(
                    query,
                    (
                        idempotency_key,
                        user_id,
                        user_name,
                        department,
                        style_no,
                        target_token,
                        target_name,
                        target_url,
                        target_path,
                        source_manifest,
                        created_at,
                    ),
                )
                return cursor.fetchone() is not None

    def pending_notifications(self, *, limit: int = 500) -> list[dict[str, Any]]:
        query = self.sql.SQL(
            """
            SELECT "通知编号" AS notification_id,
                   "幂等键" AS idempotency_key,
                   "用户标识" AS user_id,
                   "用户名称" AS user_name,
                   "运营部门" AS department,
                   "款号" AS style_no,
                   "文件名称" AS target_name,
                   "文件链接" AS target_url,
                   "文件路径" AS target_path,
                   "重试次数" AS retry_count
              FROM {}
             WHERE "状态" IN ('pending', 'failed')
               AND "重试次数" < 5
             ORDER BY "创建时间", "通知编号"
             LIMIT %s
            """
        ).format(self._table(TABLE_NOTIFICATION_QUEUE))
        with self.lock:
            with self.connection.cursor() as cursor:
                cursor.execute(query, (limit,))
                return [dict(row) for row in cursor.fetchall()]

    def mark_notification_sent(self, notification_id: int, sent_at: str) -> None:
        query = self.sql.SQL(
            """
            UPDATE {}
               SET "状态"='sent',
                   "发送时间"=%s,
                   "最后尝试时间"=%s,
                   "错误信息"=''
             WHERE "通知编号"=%s
            """
        ).format(self._table(TABLE_NOTIFICATION_QUEUE))
        self._execute(query, (sent_at, sent_at, notification_id))

    def mark_notification_failed(
        self,
        notification_id: int,
        attempted_at: str,
        error_message: str,
    ) -> None:
        query = self.sql.SQL(
            """
            UPDATE {}
               SET "状态"='failed',
                   "重试次数"="重试次数" + 1,
                   "最后尝试时间"=%s,
                   "错误信息"=%s
             WHERE "通知编号"=%s
            """
        ).format(self._table(TABLE_NOTIFICATION_QUEUE))
        self._execute(query, (attempted_at, error_message, notification_id))

    def mark_notification_skipped(
        self,
        notification_id: int,
        attempted_at: str,
        reason: str,
    ) -> None:
        query = self.sql.SQL(
            """
            UPDATE {}
               SET "状态"='skipped',
                   "最后尝试时间"=%s,
                   "错误信息"=%s
             WHERE "通知编号"=%s
            """
        ).format(self._table(TABLE_NOTIFICATION_QUEUE))
        self._execute(query, (attempted_at, reason, notification_id))

    def _table(self, table_name: str) -> Any:
        return self.sql.SQL("{}.{}").format(
            self.sql.Identifier(self.settings.schema),
            self.sql.Identifier(table_name),
        )

    def _execute(self, query: Any, parameters: tuple[Any, ...]) -> None:
        with self.lock, self.connection.transaction():
            with self.connection.cursor() as cursor:
                cursor.execute(query, parameters)

    def _fetch_snapshot(self, query: Any, parameters: tuple[Any, ...]) -> StoredSnapshot | None:
        with self.lock:
            with self.connection.cursor() as cursor:
                cursor.execute(query, parameters)
                row = cursor.fetchone()
        if row is None:
            return None
        cells = row["cells"]
        if isinstance(cells, str):
            cells = json.loads(cells)
        return StoredSnapshot(
            content_hash=str(row["content_hash"]),
            used_range=str(row["used_range"]),
            cells={str(key): str(value) for key, value in cells.items()},
            merge_count=int(row["merge_count"]),
            image_count=int(row["image_count"]),
        )

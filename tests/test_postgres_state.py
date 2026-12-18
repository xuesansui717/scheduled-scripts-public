from __future__ import annotations

from contextlib import nullcontext
import os
from unittest.mock import patch
import unittest

from size_sheet_preview.models import DriveItem, ExtractedSheet, ScanItem
from size_sheet_preview.postgres_state import PostgreSQLSnapshotStore
from size_sheet_preview.runtime_config import DatabaseSettings


class FakeCursor:
    def __init__(
        self, statements: list[str], calls: list[tuple[str, object]]
    ) -> None:
        self.statements = statements
        self.calls = calls

    def __enter__(self) -> FakeCursor:
        return self

    def __exit__(self, exc_type: object, exc: object, traceback: object) -> None:
        return None

    def execute(self, query: object, parameters: object = None) -> None:
        rendered = query.as_string(None)
        self.statements.append(rendered)
        self.calls.append((rendered, parameters))

    def fetchone(self) -> None:
        return None


class FakeConnection:
    def __init__(self) -> None:
        self.statements: list[str] = []
        self.calls: list[tuple[str, object]] = []

    def transaction(self) -> nullcontext[None]:
        return nullcontext()

    def cursor(self) -> FakeCursor:
        return FakeCursor(self.statements, self.calls)

    def close(self) -> None:
        return None


def _settings() -> DatabaseSettings:
    environment = {
        "STATE_BACKEND": "postgres",
        "SSH_TUNNEL_ENABLED": "false",
        "PGHOST": "127.0.0.1",
        "PGPORT": "5432",
        "PGDATABASE": "scheduled_jobs",
        "PGUSER": "size_sheet_user",
        "PGPASSWORD": "test-only",
        "DATABASE_SCHEMA": "size_sheet_automation",
    }
    with patch.dict(os.environ, environment, clear=True):
        return DatabaseSettings.from_environment()


class PostgreSQLStateTests(unittest.TestCase):
    def test_initialization_uses_chinese_table_and_column_names(self) -> None:
        environment = {
            "STATE_BACKEND": "postgres",
            "SSH_TUNNEL_ENABLED": "false",
            "PGHOST": "127.0.0.1",
            "PGPORT": "5432",
            "PGDATABASE": "scheduled_jobs",
            "PGUSER": "size_sheet_user",
            "PGPASSWORD": "test-only",
            "DATABASE_SCHEMA": "size_sheet_automation",
        }
        connection = FakeConnection()
        with patch.dict(os.environ, environment, clear=True):
            settings = DatabaseSettings.from_environment()
            with patch("psycopg.connect", return_value=connection):
                store = PostgreSQLSnapshotStore(settings, initialize=True)
                store.close()

        ddl = "\n".join(connection.statements)
        self.assertIn('"扫描任务记录"', ddl)
        self.assertIn('"来源扫描记录"', ddl)
        self.assertIn('"同步状态"', ddl)
        self.assertIn('"同步任务记录"', ddl)
        self.assertIn('"通知队列"', ddl)
        self.assertIn('"幂等键"', ddl)
        self.assertIn('"文件路径"', ddl)
        self.assertIn('"运行编号"', ddl)
        self.assertIn('"款号"', ddl)
        self.assertIn('"单元格内容"', ddl)
        self.assertIn('PRIMARY KEY ("来源标识", "款号")', ddl)

    def test_style_filter_is_applied_to_observation_and_sync_queries(self) -> None:
        connection = FakeConnection()
        with patch("psycopg.connect", return_value=connection):
            store = PostgreSQLSnapshotStore(_settings())
            try:
                self.assertIsNone(store.latest("source-1", "YSW409"))
                self.assertIsNone(store.latest_synced("source-1", "YSW409"))
                self.assertIsNone(store.latest("source-1"))
                self.assertIsNone(store.latest_synced("source-1"))
            finally:
                store.close()

        observation_calls = [
            (sql, params)
            for sql, params in connection.calls
            if 'FROM "size_sheet_automation"."来源扫描记录"' in sql
        ]
        synced_calls = [
            (sql, params)
            for sql, params in connection.calls
            if 'FROM "size_sheet_automation"."同步状态"' in sql
        ]
        self.assertEqual(len(observation_calls), 2)
        self.assertEqual(len(synced_calls), 2)
        filtered_observation, filtered_params = observation_calls[0]
        self.assertIn('observation."款号"=%s', filtered_observation)
        self.assertEqual(filtered_params, ("source-1", "YSW409"))
        unfiltered_observation, unfiltered_params = observation_calls[1]
        self.assertNotIn('observation."款号"=%s', unfiltered_observation)
        self.assertEqual(unfiltered_params, ("source-1",))
        filtered_synced, filtered_synced_params = synced_calls[0]
        self.assertIn('"款号"=%s', filtered_synced)
        self.assertEqual(filtered_synced_params, ("source-1", "YSW409"))
        unfiltered_synced, unfiltered_synced_params = synced_calls[1]
        self.assertNotIn('"款号"=%s', unfiltered_synced)
        self.assertEqual(unfiltered_synced_params, ("source-1",))

    def test_mark_synced_upserts_by_source_and_style(self) -> None:
        connection = FakeConnection()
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
        extracted = ExtractedSheet(
            alias="尺寸表",
            style_no="YSW409",
            boundary_row=44,
            copy_range="A1:H41",
            used_range="A1:H41",
            rows=[],
            cells={"A1": "款号", "B1": "YSW409"},
            revision="77",
            merged_cells_count=3,
            image_count=1,
            content_hash="hash-409",
        )
        item = ScanItem(
            source=source,
            action="新增",
            status="pending_review",
            extracted=extracted,
            department="运营一部",
        )
        with patch("psycopg.connect", return_value=connection):
            store = PostgreSQLSnapshotStore(_settings())
            try:
                store.mark_synced(
                    "run-1",
                    "2026-12-16T10:00:00+08:00",
                    item,
                    target_token="target-1",
                    target_name="YSW409尺寸表20261216",
                )
            finally:
                store.close()

        upsert = next(
            (sql, params)
            for sql, params in connection.calls
            if 'INSERT INTO "size_sheet_automation"."同步状态"' in sql
        )
        sql, params = upsert
        self.assertIn('ON CONFLICT("来源标识", "款号") DO UPDATE SET', sql)
        self.assertEqual(params[0], "source-1")
        self.assertEqual(params[7], "YSW409")
        self.assertEqual(params[16], "target-1")


if __name__ == "__main__":
    unittest.main()

from __future__ import annotations

from datetime import datetime
import json
from pathlib import Path
from types import SimpleNamespace
import tempfile
import unittest
from unittest.mock import Mock
from zoneinfo import ZoneInfo

from size_sheet_preview.models import (
    NON_SIZE_WORKBOOK_REASON,
    DriveItem,
    ExtractedSheet,
    NonSizeWorkbookError,
    ScanRun,
)
from size_sheet_preview.report import write_reports
from size_sheet_preview.service import PreviewService


TIMEZONE = ZoneInfo("Asia/Shanghai")


def _source(name: str, token: str = "src") -> DriveItem:
    return DriveItem(
        token=token,
        name=name,
        item_type="file" if name.lower().endswith(".xlsm") else "sheet",
        url="https://example/source",
        parent_token="folder",
        path=name,
        season="老款",
        category="老款",
    )


def _extracted(style_no: str = "XMS2028") -> ExtractedSheet:
    rows = [["款号", style_no], ["胸围", "90"]]
    return ExtractedSheet(
        alias="尺寸表",
        style_no=style_no,
        boundary_row=3,
        copy_range="A1:B2",
        used_range="A1:B2",
        rows=rows,
        cells={"A1": "款号", "B1": style_no, "A2": "胸围", "B2": "90"},
        revision="1",
        merged_cells_count=0,
        image_count=0,
        content_hash="hash",
    )


class ServiceSkipTests(unittest.TestCase):
    def _service(self) -> PreviewService:
        service = PreviewService.__new__(PreviewService)
        service.config = SimpleNamespace(
            concurrency=1,
            targets=SimpleNamespace(department_folders={"运营二部": "folder"}),
        )
        service.reader = Mock()
        service.store = Mock()
        return service

    def test_non_size_workbook_is_skipped_with_clear_reason(self) -> None:
        service = self._service()
        service.reader.extract.side_effect = NonSizeWorkbookError(NON_SIZE_WORKBOOK_REASON)
        source = _source("老款/AL002--加色生成资料2026.11.30.xlsx")
        items = service._extract_items(
            [source],
            {},
            {},
            datetime(2026, 12, 17, tzinfo=TIMEZONE),
        )
        self.assertEqual(len(items), 1)
        self.assertEqual(items[0].action, "跳过")
        self.assertEqual(items[0].status, "pending_review")
        self.assertEqual(items[0].reason, NON_SIZE_WORKBOOK_REASON)
        self.assertIsNone(items[0].extracted)

    def test_other_read_failures_remain_exceptions(self) -> None:
        service = self._service()
        service.reader.extract.side_effect = ValueError("size tab lacks boundary")
        items = service._extract_items(
            [_source("老款/YD184连衣裙.xlsx")],
            {},
            {},
            datetime(2026, 12, 17, tzinfo=TIMEZONE),
        )
        self.assertEqual(items[0].action, "异常")
        self.assertIn("lacks boundary", items[0].reason)

    def test_xlsm_is_no_longer_marked_exception_in_service_routing(self) -> None:
        service = self._service()
        service.reader.extract.return_value = _extracted("XMS2028")
        service.store.latest_synced.return_value = None
        service.store.latest.return_value = None
        service.store.compare.return_value = ("新增", None)
        items = service._extract_one(
            _source("老款/XMS2028体操服工艺单.xlsm"),
            {"XMS2028": ["运营二部"]},
            {},
            datetime(2026, 12, 17, tzinfo=TIMEZONE),
        )
        self.assertEqual(len(items), 1)
        item = items[0]
        self.assertNotEqual(item.action, "异常")
        self.assertEqual(item.action, "新增")
        self.assertNotIn("xlsm", item.reason.lower())
        self.assertEqual(item.planned_test_filename, "XMS2028尺寸表20261217")

    def test_report_stats_count_skipped_items_separately(self) -> None:
        source = _source("老款/AL003-加色BOM资料.xlsx")
        service = self._service()
        service.reader.extract.side_effect = NonSizeWorkbookError(NON_SIZE_WORKBOOK_REASON)
        items = service._extract_items(
            [source],
            {},
            {},
            datetime(2026, 12, 17, tzinfo=TIMEZONE),
        )
        run = ScanRun(
            run_id="20261217T100000-test",
            started_at="2026-12-17T10:00:00+08:00",
            finished_at="2026-12-17T10:00:01+08:00",
            items=items,
            inventory_count=1,
            excluded_count=0,
        )
        with tempfile.TemporaryDirectory() as directory:
            json_path, markdown_path = write_reports(run, Path(directory))
            payload = json.loads(json_path.read_text(encoding="utf-8"))
            markdown = markdown_path.read_text(encoding="utf-8")
        self.assertEqual(payload["action_counts"], {"跳过": 1})
        self.assertIn("非尺寸工艺单", markdown)
        self.assertNotIn("异常", payload["action_counts"])


if __name__ == "__main__":
    unittest.main()

from __future__ import annotations

import csv
import json
from pathlib import Path
import tempfile
import unittest

from size_sheet_preview.models import CompanionSheet, DriveItem, ExtractedSheet, ScanItem, ScanRun
from size_sheet_preview.report import write_reports


def _extracted(with_companion: bool, extras: list[CompanionSheet] | None = None) -> ExtractedSheet:
    companion = None
    if with_companion:
        companion = CompanionSheet(
            title="尺码表",
            copy_range="A1:D2",
            rows=[["尺码", "S", "M", "L"], ["胸围", "90", "94", "98"]],
            content_hash="companion-hash",
        )
    return ExtractedSheet(
        alias="2026-11-24退改更新尺寸表",
        style_no="AR007F27",
        boundary_row=12,
        copy_range="A1:P11",
        used_range="A1:P11",
        rows=[["款号", "AR007F27"]],
        cells={"A1": "款号", "B1": "AR007F27"},
        revision="41",
        merged_cells_count=2,
        image_count=0,
        content_hash="primary-hash",
        companion=companion,
        extra_sheets=extras or [],
    )


def _scan_item(with_companion: bool, extras: list[CompanionSheet] | None = None) -> ScanItem:
    return ScanItem(
        source=DriveItem(
            token="ar007",
            name="AR007F27--YZ生产工艺单-2026-8-3",
            item_type="sheet",
            url="https://example/sheets/ar007",
            parent_token="kids",
            path="27SS/童装/AR007F27--YZ生产工艺单-2026-8-3",
            season="27SS",
            category="童装",
        ),
        action="无变化",
        status="pending_review",
        extracted=_extracted(with_companion, extras),
        department="运营二部（童装2部）",
        planned_test_filename="AR007F27尺寸表20261205",
    )


class ReportCompanionTests(unittest.TestCase):
    def test_report_writes_companion_csv_and_marks_it_in_markdown(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            output_root = Path(directory)
            run = ScanRun(
                run_id="run-1",
                started_at="2026-12-05T02:10:00+08:00",
                finished_at="2026-12-05T02:20:00+08:00",
                items=[_scan_item(with_companion=True)],
                inventory_count=1,
                excluded_count=0,
            )
            json_path, markdown_path = write_reports(run, output_root)
            companion_csv = output_root / "run-1" / "items" / "AR007F27-ar007-companion.csv"
            self.assertTrue(companion_csv.is_file())
            with companion_csv.open(encoding="utf-8", newline="") as handle:
                rows = list(csv.reader(handle))
            self.assertEqual(rows[0], ["尺码", "S", "M", "L"])
            markdown = markdown_path.read_text(encoding="utf-8")
            self.assertIn("伴随页", markdown)
            self.assertIn("尺码表", markdown)
            self.assertIn("AR007F27-ar007-companion.csv", markdown)
            payload = json_path.read_text(encoding="utf-8")
            self.assertIn('"copy_range": "A1:D2"', payload)
            self.assertNotIn('"rows"', payload.split('"companion"')[1].split("}")[0])

    def test_report_without_companion_keeps_legacy_shape(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            output_root = Path(directory)
            run = ScanRun(
                run_id="run-2",
                started_at="2026-12-05T02:10:00+08:00",
                finished_at="2026-12-05T02:20:00+08:00",
                items=[_scan_item(with_companion=False)],
                inventory_count=1,
                excluded_count=0,
            )
            json_path, markdown_path = write_reports(run, output_root)
            companion_csv = output_root / "run-2" / "items" / "AR007F27-ar007-companion.csv"
            self.assertFalse(companion_csv.exists())
            markdown = markdown_path.read_text(encoding="utf-8")
            self.assertIn("伴随页", markdown)
            payload = json.loads(json_path.read_text(encoding="utf-8"))
            extracted_payload = payload["items"][0]["extracted"]
            self.assertIsNone(extracted_payload["companion"])


    def test_report_writes_extra_sheet_csvs_and_marks_them_in_markdown(self) -> None:
        extras = [
            CompanionSheet(
                title="尺寸&工艺",
                copy_range="A1:B11",
                rows=[["款号", "AR007F27"], ["", "退改前工艺留档"]],
                content_hash="extra-hash-1",
            ),
            CompanionSheet(
                title="首单尺码表",
                copy_range="A1:B4",
                rows=[["款号", "AR007F27"], ["裁床要求", ""]],
                content_hash="extra-hash-2",
            ),
        ]
        with tempfile.TemporaryDirectory() as directory:
            output_root = Path(directory)
            run = ScanRun(
                run_id="run-4",
                started_at="2026-12-05T02:10:00+08:00",
                finished_at="2026-12-05T02:20:00+08:00",
                items=[_scan_item(with_companion=True, extras=extras)],
                inventory_count=1,
                excluded_count=0,
            )
            json_path, markdown_path = write_reports(run, output_root)
            first_extra = output_root / "run-4" / "items" / "AR007F27-ar007-extra-0.csv"
            second_extra = output_root / "run-4" / "items" / "AR007F27-ar007-extra-1.csv"
            self.assertTrue(first_extra.is_file())
            self.assertTrue(second_extra.is_file())
            with first_extra.open(encoding="utf-8", newline="") as handle:
                self.assertEqual(next(csv.reader(handle)), ["款号", "AR007F27"])
            markdown = markdown_path.read_text(encoding="utf-8")
            self.assertIn("额外尺寸页", markdown)
            self.assertIn("尺寸&工艺", markdown)
            self.assertIn("AR007F27-ar007-extra-0.csv", markdown)
            self.assertIn("AR007F27-ar007-extra-1.csv", markdown)
            payload = json.loads(json_path.read_text(encoding="utf-8"))
            extra_payloads = payload["items"][0]["extracted"]["extra_sheets"]
            self.assertEqual([extra["title"] for extra in extra_payloads], ["尺寸&工艺", "首单尺码表"])
            self.assertNotIn("rows", extra_payloads[0])

    def test_report_without_extras_keeps_legacy_columns(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            output_root = Path(directory)
            run = ScanRun(
                run_id="run-5",
                started_at="2026-12-05T02:10:00+08:00",
                finished_at="2026-12-05T02:20:00+08:00",
                items=[_scan_item(with_companion=False)],
                inventory_count=1,
                excluded_count=0,
            )
            json_path, markdown_path = write_reports(run, output_root)
            markdown = markdown_path.read_text(encoding="utf-8")
            self.assertIn("| 额外尺寸页 |", markdown)
            self.assertNotIn("AR007F27-ar007-extra-0.csv", markdown)
            payload = json.loads(json_path.read_text(encoding="utf-8"))
            self.assertEqual(payload["items"][0]["extracted"]["extra_sheets"], [])
            self.assertNotIn("-extra-0.csv", json_path.read_text(encoding="utf-8"))

    def test_report_writes_empty_csv_for_blank_companion(self) -> None:
        blank_companion = CompanionSheet(
            title="尺码表",
            copy_range="",
            rows=[],
            content_hash="blank-hash",
        )
        item = _scan_item(with_companion=True)
        assert item.extracted is not None
        item.extracted.companion = blank_companion
        with tempfile.TemporaryDirectory() as directory:
            output_root = Path(directory)
            run = ScanRun(
                run_id="run-3",
                started_at="2026-12-05T02:10:00+08:00",
                finished_at="2026-12-05T02:20:00+08:00",
                items=[item],
                inventory_count=1,
                excluded_count=0,
            )
            json_path, markdown_path = write_reports(run, output_root)
            companion_csv = output_root / "run-3" / "items" / "AR007F27-ar007-companion.csv"
            self.assertTrue(companion_csv.is_file())
            self.assertEqual(companion_csv.read_bytes(), b"")
            markdown = markdown_path.read_text(encoding="utf-8")
            self.assertIn("伴随页 尺码表", markdown)
            payload = json.loads(json_path.read_text(encoding="utf-8"))
            companion_payload = payload["items"][0]["extracted"]["companion"]
            self.assertEqual(companion_payload["copy_range"], "")
            self.assertNotIn("rows", companion_payload)


class ReportCompanionStatsTests(unittest.TestCase):
    def test_markdown_distinguishes_cropped_tabs_and_counts_only_whole_tabs(self) -> None:
        extras = [
            CompanionSheet(
                title="尺寸&工艺",
                copy_range="A1:B2",
                rows=[["款号", "AR007F27"], ["日期", "2026/12/01"]],
                merged_cells_count=4,
                image_count=1,
                content_hash="whole-extra",
                boundary_row=None,
            ),
            CompanionSheet(
                title="首单尺码表",
                copy_range="A1:B1",
                rows=[["款号", "AR007F27"]],
                merged_cells_count=0,
                image_count=0,
                content_hash="cropped-extra",
                boundary_row=3,
            ),
        ]
        item = _scan_item(with_companion=True, extras=extras)
        assert item.extracted is not None and item.extracted.companion is not None
        item.extracted.companion.merged_cells_count = 3
        item.extracted.companion.image_count = 2
        item.extracted.companion.boundary_row = None
        with tempfile.TemporaryDirectory() as directory:
            output_root = Path(directory)
            run = ScanRun(
                run_id="run-stats",
                started_at="2026-12-05T02:10:00+08:00",
                finished_at="2026-12-05T02:20:00+08:00",
                items=[item],
                inventory_count=1,
                excluded_count=0,
            )
            _, markdown_path = write_reports(run, output_root)
            markdown = markdown_path.read_text(encoding="utf-8")
        # Primary 2 + whole companion 3 + whole extra 4 = 9 merges;
        # primary 0 + companion 2 + extra 1 = 3 images. Cropped extra is
        # described separately and its (zeroed) totals are not asserted.
        self.assertIn("保留页源统计：合并单元格 9，图片 3", markdown)
        self.assertIn("不做整页图片/合并数量断言", markdown)
        self.assertIn("按边界裁剪的页签（首单尺码表）", markdown)
        self.assertNotIn("伴随页/额外尺寸页当前整页保留", markdown)


class ReportNamingUncertaintyTests(unittest.TestCase):
    def test_uncertain_pages_are_written_to_json_and_markdown(self) -> None:
        extras = [
            CompanionSheet(
                title="尺寸&工艺",
                copy_range="A1:B2",
                rows=[["日期", "2026/12/01"], ["样衣备注", ""]],
                content_hash="extra-hash",
            )
        ]
        with tempfile.TemporaryDirectory() as directory:
            output_root = Path(directory)
            run = ScanRun(
                run_id="run-u1",
                started_at="2026-12-05T02:10:00+08:00",
                finished_at="2026-12-05T02:20:00+08:00",
                items=[_scan_item(with_companion=False, extras=extras)],
                inventory_count=1,
                excluded_count=0,
            )
            _, markdown_path = write_reports(run, output_root)
            payload = json.loads(
                (output_root / "run-u1" / "naming-uncertainties.json").read_text(
                    encoding="utf-8"
                )
            )
            self.assertEqual(payload["count"], 1)
            record = payload["items"][0]
            self.assertEqual(
                set(record),
                {
                    "style_no",
                    "source_token",
                    "source_sheet",
                    "role",
                    "uncertainty_reason",
                    "clues",
                    "suggestion",
                    "status",
                },
            )
            self.assertEqual(record["style_no"], "AR007F27")
            self.assertEqual(record["source_token"], "ar007")
            self.assertEqual(record["source_sheet"], "尺寸&工艺")
            self.assertEqual(record["role"], "额外页")
            self.assertEqual(
                record["uncertainty_reason"],
                "确认日期 2026/12/01 晚于主表确认日期 2026/11/24，无法判断版本",
            )
            self.assertEqual(record["status"], "待确认")
            self.assertEqual(
                set(record["clues"]),
                {
                    "sheet_title",
                    "content_dates",
                    "source_created_date",
                    "source_modified_date",
                },
            )
            markdown = markdown_path.read_text(encoding="utf-8")
            self.assertIn("## 命名不确定清单（待确认）", markdown)
            self.assertIn("尺寸&工艺", markdown)
            self.assertIn("待确认", markdown)

    def test_fully_dated_style_writes_an_empty_uncertainty_list(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            output_root = Path(directory)
            run = ScanRun(
                run_id="run-u2",
                started_at="2026-12-05T02:10:00+08:00",
                finished_at="2026-12-05T02:20:00+08:00",
                items=[_scan_item(with_companion=False)],
                inventory_count=1,
                excluded_count=0,
            )
            _, markdown_path = write_reports(run, output_root)
            payload = json.loads(
                (output_root / "run-u2" / "naming-uncertainties.json").read_text(
                    encoding="utf-8"
                )
            )
            self.assertEqual(payload["items"], [])
            self.assertEqual(payload["count"], 0)
            markdown = markdown_path.read_text(encoding="utf-8")
            self.assertIn("所有保留尺寸页的日期与版本均可确定", markdown)


if __name__ == "__main__":
    unittest.main()

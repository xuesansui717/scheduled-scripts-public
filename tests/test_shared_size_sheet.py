from __future__ import annotations

from dataclasses import replace
from datetime import datetime
import csv
import hashlib
import json
from pathlib import Path
from types import SimpleNamespace
import tempfile
import unittest
from zoneinfo import ZoneInfo

from size_sheet_preview.extraction import (
    build_companion_sheet,
    build_extracted_sheet,
    build_style_variant,
    find_sheet_style_numbers,
    find_style_numbers,
    _declared_style_numbers_in_cell,
    _style_references_in_cell,
    _style_field_value,
)
from size_sheet_preview.feishu_reader import FeishuReader
from size_sheet_preview.models import (
    DriveItem,
    ExtractedSheet,
    ResponsiblePerson,
    ScanItem,
    ScanRun,
)
from size_sheet_preview.report import preview_csv_name, write_reports
from size_sheet_preview.service import PreviewService
from size_sheet_preview.state import SnapshotStore
from size_sheet_preview.test_writer import DepartmentTestWriter, _page_rows_from_csvs
from size_sheet_preview.xlsx_reader import read_xlsx_size_sheet

from tests.test_feishu_reader import FakeCLI, config as reader_config
from tests.test_test_writer import StatefulFakeCLI
from tests.test_xlsx_reader import write_workbook


FIXTURE_PATH = Path(__file__).parent / "fixtures" / "shared_size_sheet_workbook.json"
SHARED_TOKEN = "shared_fixture_book"
PRIORITY = {
    "YSW409": SHARED_TOKEN,
    "YSW416": SHARED_TOKEN,
    "YSW418": SHARED_TOKEN,
}


def _load_fixture() -> dict:
    return json.loads(FIXTURE_PATH.read_text(encoding="utf-8"))


def _fixture_item(payload: dict) -> DriveItem:
    return DriveItem(**payload["item"])


def _fixture_cli(payload: dict) -> FakeCLI:
    cli = FakeCLI()
    token = payload["item"]["token"]
    cli.workbooks[token] = payload["workbook"]
    for sheet_id, rows in payload["rows"].items():
        cli.sheet_rows[(token, sheet_id)] = rows
    cli.boundaries[(token, "size")] = [{"value": "裁床要求"}]
    return cli


def _shared_extracted(payload: dict) -> ExtractedSheet:
    reader = FeishuReader(reader_config(), _fixture_cli(payload))
    return reader.extract(_fixture_item(payload))


def _single_style_extracted(style_no: str, source_name: str = "legacy.xlsx") -> ExtractedSheet:
    rows = [
        (1, ["款号", style_no, ""]),
        (3, ["尺码", "S", "M"]),
        (4, ["通用部位", "10", "11"]),
        (5, ["裁床要求", "", ""]),
    ]
    return build_extracted_sheet(
        alias="尺寸表",
        source_name=source_name,
        parsed_rows=rows,
        boundary_row=5,
        revision="1",
        merged_cells_count=0,
        image_count=0,
    )


def _old_source(token: str, style_no: str) -> DriveItem:
    return DriveItem(
        token=token,
        name=f"{style_no}--旧独立生产工艺单.xlsx",
        item_type="file",
        url=f"https://example.test/file/{token}",
        parent_token="kids",
        path=f"27SS/童装/{style_no}--旧独立生产工艺单.xlsx",
        season="27SS",
        category="童装",
    )


def _make_item(
    source: DriveItem,
    extracted: ExtractedSheet,
    *,
    department: str = "运营一部",
    filename: str = "test",
) -> ScanItem:
    return ScanItem(
        source=source,
        action="新增",
        status="pending_review",
        extracted=extracted,
        department=department,
        planned_test_filename=filename,
    )


class SharedFixtureExtractionTests(unittest.TestCase):
    def test_shared_fixture_matches_all_three_declared_styles(self) -> None:
        payload = _load_fixture()
        cli = _fixture_cli(payload)
        reader = FeishuReader(reader_config(), cli)

        extracted = reader.extract(_fixture_item(payload))

        self.assertEqual(extracted.style_no, "YSW418")
        self.assertEqual(extracted.style_nos, ["YSW409", "YSW416", "YSW418"])
        self.assertEqual(extracted.alias, "尺寸表")
        # The retained primary page stops at row 43; the boundary row and the
        # footer note below it are never part of extracted source content.
        self.assertEqual(extracted.copy_range, "A1:H43")
        self.assertEqual(extracted.rows[3][1:7], ["12-18Months", "18-24Months", "2T", "3T", "4T", "5T"])
        self.assertNotIn("A44", extracted.cells)
        self.assertNotIn("A45", extracted.cells)
        # Only the primary size tab is read. Per-style BOM tabs and notes must
        # not expand or replace the declared shared attribution.
        self.assertEqual([call[1] for call in cli.csv_get_calls], ["size"])
        self.assertEqual(extracted.extra_sheets, [])
        self.assertIsNone(extracted.companion)
        for absent in ("YSW999", "YSW888", "YSW777", "YSW666", "YSW555"):
            self.assertNotIn(absent, extracted.style_nos)
        # The shared source content still contains its own rows; per-style
        # filtering happens in build_style_variant for each dispatched copy.
        self.assertEqual(extracted.cells.get("A26"), "YSW418专用侧拼条宽")

    def test_shared_fixture_xlsx_path_uses_same_declared_attribution(self) -> None:
        payload = _load_fixture()
        primary_rows = [
            (index, cells)
            for index, cells in enumerate(payload["rows"]["size"], start=1)
        ]
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "YSW418--联合生产工艺单-脱敏样例.xlsx"
            write_workbook(
                path,
                [
                    ("尺寸表", primary_rows),
                    ("YSW409", [(1, ["花色", "YSW409-01", "YSW999"])]),
                    ("YSW416", [(1, ["花色", "YSW416-01", "YSW888"])]),
                    ("YSW418", [(1, ["花色", "YSW418-01", "YSW777"])]),
                ],
            )
            extracted = read_xlsx_size_sheet(
                path,
                path.name,
                ("尺寸&工艺", "尺码表", "尺寸表"),
                "裁床要求",
                "1",
            )
        self.assertEqual(extracted.style_no, "YSW418")
        self.assertEqual(extracted.style_nos, ["YSW409", "YSW416", "YSW418"])
        self.assertEqual(extracted.copy_range, "A1:H43")

    def test_title_must_be_pure_style_list_before_size_keyword(self) -> None:
        # Prose/notes mentioning styles and 尺寸表 are not declarations; the
        # 款号 field remains the only attribution.
        note_only = [
            (1, ["款号", "YSW418"]),
            (3, ["备注：YSW409专用，参考YSW409、YSW416尺寸表配置", ""]),
            (4, ["裁床要求"]),
        ]
        self.assertEqual(find_style_numbers(note_only, "fallback.xlsx"), ["YSW418"])
        self.assertEqual(find_sheet_style_numbers(note_only, "fallback.xlsx"), ["YSW418"])

        # A pure title cell is honoured; if it contradicts the 款号 field the
        # source fails closed instead of guessing which style wins.
        conflict = [
            (1, ["款号", "YSW418"]),
            (3, ["备注：YSW409专用，参考YSW409、YSW416尺寸表配置", "YSW410尺寸表"]),
            (4, ["裁床要求"]),
        ]
        with self.assertRaisesRegex(ValueError, "conflict with size-sheet title"):
            find_sheet_style_numbers(conflict, "fallback.xlsx")

    def test_conflicting_style_field_and_title_fails_closed(self) -> None:
        rows = [
            (1, ["款号", "YSW418"]),
            (3, ["YSW409、YSW416尺寸表"]),
            (4, ["裁床要求"]),
        ]
        with self.assertRaisesRegex(ValueError, "conflict with size-sheet title"):
            find_sheet_style_numbers(rows, "fallback.xlsx")

    def test_conflicting_title_lists_fail_closed(self) -> None:
        rows = [
            (1, ["YSW409、YSW416尺寸表", "YSW416、YSW418尺寸表"]),
            (2, ["裁床要求"]),
        ]
        with self.assertRaisesRegex(ValueError, "Conflicting style lists"):
            find_style_numbers(rows, "fallback.xlsx")

    def test_multiple_styles_only_in_style_field_still_rejected(self) -> None:
        rows = [
            (1, ["款号", "YSW409/YSW416/YSW418"]),
            (2, ["裁床要求"]),
        ]
        with self.assertRaisesRegex(ValueError, "Multiple style numbers found"):
            find_sheet_style_numbers(rows, "fallback.xlsx")

    def test_single_style_without_title_keeps_legacy_behavior_and_hash(self) -> None:
        rows = [(1, ["款号", "YSW416"]), (3, ["尺寸", "10", "20"]), (4, ["裁床要求"])]
        extracted = build_extracted_sheet(
            alias="尺寸表",
            source_name="fallback.xlsx",
            parsed_rows=rows,
            boundary_row=4,
            revision="1",
            merged_cells_count=0,
            image_count=0,
        )
        self.assertEqual(extracted.style_no, "YSW416")
        self.assertEqual(extracted.style_nos, ["YSW416"])
        self.assertNotIn("style_nos", extracted.content_hash)
        # Same payload without style_nos must hash identically to the legacy
        # single-style hash (range + cells only).
        canonical = {
            "range": "A1:C3",
            "cells": sorted(extracted.cells.items()),
        }
        legacy_hash = hashlib.sha256(
            json.dumps(canonical, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        ).hexdigest()
        self.assertEqual(extracted.content_hash, legacy_hash)

    def test_multiple_style_fields_conflicting_fail_closed(self) -> None:
        conflict = [
            (1, ["款号", "YSW418", "款号", "YSW416"]),
            (2, ["裁床要求"]),
        ]
        with self.assertRaisesRegex(ValueError, "Conflicting style numbers in 款号 fields"):
            find_style_numbers(conflict, "fallback.xlsx")
        same = [
            (1, ["款号", "YSW418", "款号", "YSW418"]),
            (2, ["裁床要求"]),
        ]
        self.assertEqual(find_style_numbers(same, "fallback.xlsx"), ["YSW418"])


class SharedTitleParserBoundaryTests(unittest.TestCase):
    def test_pure_numeric_title_is_not_a_style_declaration(self) -> None:
        rows = [
            (1, ["款号", "YSW418"]),
            (3, ["2026尺寸表"]),
            (4, ["裁床要求"]),
        ]
        self.assertEqual(find_style_numbers(rows, "fallback.xlsx"), ["YSW418"])
        self.assertEqual(find_sheet_style_numbers(rows, "fallback.xlsx"), ["YSW418"])
        # Without 款号 the numeric title is still ignored and the file-name
        # fallback restores the legacy single-style behavior.
        rows_without_style = [
            (1, ["2026尺寸表"]),
            (2, ["尺码", "S", "M"]),
            (3, ["裁床要求"]),
        ]
        self.assertEqual(
            find_sheet_style_numbers(rows_without_style, "YSW418--单款尺寸表.xlsx"),
            ["YSW418"],
        )
        date_range = [(1, ["款号", "YSW418"]), (2, ["2026-2027尺寸表"])]
        self.assertEqual(find_style_numbers(date_range, "fallback.xlsx"), ["YSW418"])

    def test_title_declarations_handle_fullwidth_case_and_punctuation(self) -> None:
        rows = [
            (1, ["款号", "YSW409"]),
            (3, ["ｙｓｗ409、ＹＳＷ416 / ysw418尺码表（单位：厘米）"]),
            (4, ["裁床要求"]),
        ]
        self.assertEqual(
            find_style_numbers(rows, "fallback.xlsx"),
            ["YSW409", "YSW416", "YSW418"],
        )
        spaced = [(1, ["YSW409 、 YSW416尺寸表"])]
        self.assertEqual(find_style_numbers(spaced, "fallback.xlsx"), ["YSW409", "YSW416"])

    def test_ambiguous_title_declarations_fail_closed(self) -> None:
        cases = [
            "YSW409尺寸表、YSW416尺寸表",
            "YSW409尺寸表（YSW416用）",
            "YSW409尺寸表 YSW416",
            "YSW409尺寸表YSW416",
            "YSW409 YSW416尺寸表",
            "YSW409-YSW416尺寸表",
        ]
        for title in cases:
            with self.subTest(title=title):
                with self.assertRaises(ValueError):
                    find_style_numbers([(3, [title])], "fallback.xlsx")

    def test_style_header_scan_uses_absolute_row_limit_15(self) -> None:
        ignored = [
            (1, ["款号", "YSW418"]),
            (16, ["YSW409、YSW416尺寸表"]),
            (20, ["裁床要求"]),
        ]
        self.assertEqual(find_style_numbers(ignored, "fallback.xlsx"), ["YSW418"])
        parsed = [
            (1, ["款号", "YSW409"]),
            (15, ["YSW409、YSW416尺寸表"]),
            (20, ["裁床要求"]),
        ]
        self.assertEqual(
            find_style_numbers(parsed, "fallback.xlsx"),
            ["YSW409", "YSW416"],
        )


class RoundThreeParserTests(unittest.TestCase):
    def test_plain_size_sheet_note_is_not_a_style_declaration(self) -> None:
        for title in ("尺寸表/尺码表说明", "尺码表说明", "尺寸表（单位：厘米）"):
            with self.subTest(title=title):
                self.assertEqual(_declared_style_numbers_in_cell(title), [])

    def test_single_style_title_forms_keep_legacy_fallback(self) -> None:
        for title, expected in (
            ("尺码表（YSW418）", []),
            ("YSW409-2026尺寸表", []),
            ("YSW 409尺寸表", []),
            ("YSW409尺寸表", ["YSW409"]),
        ):
            with self.subTest(title=title):
                self.assertEqual(_declared_style_numbers_in_cell(title), expected)

    def test_ambiguous_style_lists_still_fail_closed(self) -> None:
        for title in (
            "YSW409 YSW416尺寸表",
            "YSW409尺寸表、YSW416尺寸表",
            "YSW409尺寸表（YSW416用）",
            "YSW409YSW416尺寸表",
            "YSW409-YSW416尺寸表",
        ):
            with self.subTest(title=title), self.assertRaises(ValueError):
                _declared_style_numbers_in_cell(title)

    def test_cell_level_negation_and_common_scope_are_conservative(self) -> None:
        for text in (
            "不只是YSW409专用",
            "不建议仅YSW409使用",
            "不推荐YSW416专用",
            "仅限YSW418（其他款通用）",
        ):
            with self.subTest(text=text):
                _styles, exclusive, _owns = _style_references_in_cell(
                    text, row_label=True
                )
                self.assertEqual(exclusive, set())

    def test_compound_and_remote_style_fields_are_recognized(self) -> None:
        self.assertEqual(_style_field_value("YSW418（共用）"), (["YSW418"], "", True))
        self.assertEqual(
            _style_field_value("YSW409、YSW416、YSW418通用"),
            (["YSW409", "YSW416", "YSW418"], "", True),
        )
        styles, warning, recognized = _style_field_value("YSW409YSW416")
        self.assertIsNone(styles)
        self.assertTrue(recognized)
        self.assertIn("未分隔拼接款号", warning)


class SharedStyleVariantTests(unittest.TestCase):
    def setUp(self) -> None:
        self.payload = _load_fixture()
        self.extracted = _shared_extracted(self.payload)

    def _variant(self, style_no: str) -> ExtractedSheet:
        return build_style_variant(self.extracted, style_no)

    def test_each_style_variant_filters_other_exclusive_rows_and_keeps_common_rows(self) -> None:
        v409 = self._variant("YSW409")
        v416 = self._variant("YSW416")
        v418 = self._variant("YSW418")

        self.assertEqual([len(v.rows) for v in (v409, v416, v418)], [41, 41, 42])
        self.assertEqual([v.copy_range for v in (v409, v416, v418)], ["A1:H41", "A1:H41", "A1:H42"])
        self.assertEqual([v.cells["B1"] for v in (v409, v416, v418)], ["YSW409", "YSW416", "YSW418"])
        self.assertEqual([v.deleted_source_rows for v in (v409, v416, v418)], [[26, 27], [26, 27], [27]])
        self.assertEqual([v.cell_overrides for v in (v409, v416, v418)], [{"B1": "YSW409"}, {"B1": "YSW416"}, {}])

        # Other styles' exclusive rows disappear; the target's own exclusive
        # row remains; common measurement/tolerance rows are untouched.
        for variant in (v409, v416):
            rendered = [cell for row in variant.rows for cell in row]
            self.assertFalse(any("YSW418专用侧拼条宽" in cell for cell in rendered))
            self.assertFalse(any("YSW999专用领口贴边" in cell for cell in rendered))
            self.assertIn("YSW888", rendered)
            self.assertIn("参考YSW777尺寸表附件", rendered)
            self.assertEqual([decision.row_number for decision in variant.filtered_rows], [26, 27])
            self.assertEqual([decision.row_number for decision in variant.retained_style_mentions], [32, 37])
        self.assertEqual(
            [decision.row_number for decision in v418.retained_style_mentions],
            [32, 37],
        )
        v418_rendered = [cell for row in v418.rows for cell in row]
        self.assertIn("YSW418专用侧拼条宽", v418_rendered)
        self.assertFalse(any("YSW999专用领口贴边" in cell for cell in v418_rendered))
        self.assertIn("参考YSW777尺寸表附件", v418_rendered)

        # All twenty common part rows and tolerances stay byte-identical.
        for variant in (v409, v416, v418):
            for row_index in range(5, 25):
                self.assertEqual(variant.rows[row_index], self.extracted.rows[row_index])
            self.assertEqual(variant.rows[24][0], "通用部位20")
        self.assertEqual(v409.filtered_rows[0].text, "YSW418专用侧拼条宽 | 1.0 | 1.0 | 1.0 | 1.0 | 1.1 | 1.1 | ±0.2")
        self.assertIn("仅属于他款 YSW418", v409.filtered_rows[0].reason)
        for decision in v409.retained_style_mentions:
            self.assertIn("保守保留待确认", decision.reason)

    @staticmethod
    def _shared_sheet(rows: list[tuple[int, list[str]]], boundary: int):
        return build_extracted_sheet(
            alias="尺寸表",
            source_name="shared.xlsx",
            parsed_rows=rows,
            boundary_row=boundary,
            revision="1",
            merged_cells_count=0,
            image_count=0,
        )

    def test_metadata_row_with_other_style_wording_is_never_deleted(self) -> None:
        rows = [
            (1, ["款号", "YSW418", "YSW418专用说明，YSW409、YSW416、YSW418尺寸表"]),
            (2, ["YSW409、YSW416、YSW418尺寸表", "YSW418专用备注"]),
            (3, ["YSW418专用侧拼条宽", "1.0"]),
            (4, ["通用部位", "2.0"]),
            (5, ["裁床要求"]),
        ]
        extracted = self._shared_sheet(rows, 5)
        for style in ("YSW409", "YSW416"):
            with self.subTest(style=style):
                variant = build_style_variant(extracted, style)
                self.assertEqual(variant.deleted_source_rows, [3])
                self.assertEqual(variant.rows[0][2], "YSW418专用说明，YSW409、YSW416、YSW418尺寸表")
                self.assertEqual(variant.rows[1][1], "YSW418专用备注")
        for style in ("YSW418",):
            with self.subTest(style=style):
                variant = build_style_variant(extracted, style)
                self.assertEqual(variant.deleted_source_rows, [])
                self.assertEqual(variant.rows[2][0], "YSW418专用侧拼条宽")
                audit_rows = {
                    decision.row_number for decision in variant.retained_style_mentions
                }
                self.assertIn(1, audit_rows)
                self.assertIn(2, audit_rows)

    def test_compound_style_field_is_rewritten_for_every_style(self) -> None:
        extracted = self._shared_sheet(
            [
                (1, ["款号", "", "", "YSW409、YSW416、YSW418通用"]),
                (2, ["YSW409、YSW416、YSW418尺寸表"]),
                (3, ["通用部位", "1.0"]),
                (4, ["裁床要求"]),
            ],
            4,
        )
        statuses = []
        for style in ("YSW409", "YSW416", "YSW418"):
            variant = build_style_variant(extracted, style)
            statuses.append(variant.style_field_status)
            self.assertEqual(variant.style_field_cells, ["D1"])
            self.assertEqual(variant.cells["D1"], style)
            self.assertEqual(variant.cell_overrides, {"D1": style})
        self.assertEqual(statuses, ["rewritten", "rewritten", "rewritten"])

    def test_unresolved_style_field_is_audited_not_silently_kept(self) -> None:
        extracted = self._shared_sheet(
            [
                (1, ["款号", "YSW418-2026"]),
                (2, ["YSW409、YSW416、YSW418尺寸表"]),
                (3, ["通用部位", "1.0"]),
                (4, ["裁床要求"]),
            ],
            4,
        )
        for style in ("YSW409", "YSW416", "YSW418"):
            with self.subTest(style=style):
                variant = build_style_variant(extracted, style)
                self.assertEqual(variant.style_field_status, "unresolved")
                self.assertIn("无法安全识别", variant.style_field_warning)
                self.assertEqual(variant.cell_overrides, {})
                self.assertEqual(variant.cells["B1"], "YSW418-2026")

    def test_variant_hashes_are_stable_per_style_and_distinct(self) -> None:
        first = {style: self._variant(style).content_hash for style in ("YSW409", "YSW416", "YSW418")}
        second = {style: self._variant(style).content_hash for style in ("YSW409", "YSW416", "YSW418")}
        self.assertEqual(first, second)
        self.assertEqual(len(set(first.values())), 3)
        self.assertNotIn(self.extracted.content_hash, first.values())
        for style, variant in ((style, self._variant(style)) for style in ("YSW409", "YSW416", "YSW418")):
            self.assertEqual(variant.style_no, style)
            self.assertEqual(variant.style_nos, ["YSW409", "YSW416", "YSW418"])
            self.assertEqual(variant.boundary_row, 44)

    def test_single_style_variant_returns_original_extraction_unchanged(self) -> None:
        single = _single_style_extracted("YSW416")
        variant = build_style_variant(single, "YSW416")
        self.assertIs(variant, single)
        self.assertEqual(variant.content_hash, single.content_hash)
        self.assertEqual(variant.deleted_source_rows, [])
        self.assertEqual(variant.cell_overrides, {})
        with self.assertRaisesRegex(ValueError, "not declared"):
            build_style_variant(single, "YSW418")

    def test_negated_exclusive_wording_is_retained_not_deleted(self) -> None:
        rows = [
            (1, ["款号", "YSW409"]),
            (3, ["YSW409、YSW416尺寸表"]),
            (4, ["不适用于YSW409使用面料", "1.0"]),
            (5, ["不仅限YSW416使用", "2.0"]),
            (6, ["非YSW409专用辅料", "3.0"]),
            (7, ["YSW409非专用说明", "4.0"]),
            (8, ["YSW416专用", "5.0"]),
            (9, ["裁床要求"]),
        ]
        extracted = build_extracted_sheet(
            alias="尺寸表",
            source_name="shared.xlsx",
            parsed_rows=rows,
            boundary_row=9,
            revision="1",
            merged_cells_count=0,
            image_count=0,
        )
        v409 = build_style_variant(extracted, "YSW409")
        self.assertEqual(v409.deleted_source_rows, [8])
        rendered = [cell for row in v409.rows for cell in row]
        self.assertIn("不适用于YSW409使用面料", rendered)
        self.assertIn("不仅限YSW416使用", rendered)
        self.assertIn("非YSW409专用辅料", rendered)
        self.assertIn("YSW409非专用说明", rendered)
        self.assertEqual(
            [decision.row_number for decision in v409.retained_style_mentions],
            [4, 5, 6, 7],
        )

    def test_label_scoped_and_marker_rules_are_conservative(self) -> None:
        rows = [
            (1, ["款号", "YSW418"]),
            (3, ["YSW409、YSW416、YSW418尺寸表"]),
            (4, ["通用部位", "10", "11"]),
            (5, ["YSW418裤子侧拼条宽", "1.0"]),
            (6, ["仅限YSW409使用面料", "2.0"]),
            (7, ["YSW409/YSW416共用说明", "3.0"]),
            (8, ["YSW409专用且参考YSW416", "4.0"]),
            (9, ["共同测量通用部位", "5.0"]),
            (10, ["裁床要求"]),
        ]
        extracted = build_extracted_sheet(
            alias="尺寸表",
            source_name="shared.xlsx",
            parsed_rows=rows,
            boundary_row=10,
            revision="1",
            merged_cells_count=0,
            image_count=0,
        )
        v409 = build_style_variant(extracted, "YSW409")
        v416 = build_style_variant(extracted, "YSW416")
        v418 = build_style_variant(extracted, "YSW418")
        self.assertEqual(v409.deleted_source_rows, [5])
        self.assertEqual(v416.deleted_source_rows, [5, 6])
        self.assertEqual(v418.deleted_source_rows, [6])
        self.assertEqual(v409.cells["B1"], "YSW409")
        self.assertEqual(v418.cells["B1"], "YSW418")
        for variant, handled in ((v409, "仅限YSW409使用面料"), (v416, "YSW409/YSW416共用说明"), (v418, "YSW409专用且参考YSW416")):
            rendered = [cell for row in variant.rows for cell in row]
            self.assertIn(handled, rendered)
            self.assertIn("YSW409/YSW416共用说明", rendered)
            self.assertIn("YSW409专用且参考YSW416", rendered)
            self.assertIn("共同测量通用部位", rendered)
            retained = {(d.row_number, tuple(d.styles)) for d in variant.retained_style_mentions}
            self.assertIn((7, ("YSW409", "YSW416")), retained)
            self.assertIn((8, ("YSW409", "YSW416")), retained)
        self.assertEqual(v409.filtered_rows[0].row_number, 5)
        self.assertIn("YSW418", v409.filtered_rows[0].reason)


class SharedServiceFanOutTests(unittest.TestCase):
    def _service(
        self,
        reader,
        *,
        department_folders: dict[str, str] | None = None,
        style_source_priority: dict[str, str] | None = None,
    ) -> PreviewService:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        store = SnapshotStore(Path(directory.name) / "state.sqlite3")
        self.addCleanup(store.close)
        service = PreviewService.__new__(PreviewService)
        service.config = SimpleNamespace(
            concurrency=1,
            source=SimpleNamespace(style_source_priority=style_source_priority or {}),
            targets=SimpleNamespace(
                department_folders=department_folders
                or {"运营一部": "d1", "运营二部": "d2", "运营三部": "d3"}
            ),
        )
        service.reader = reader
        service.store = store
        service.timezone = ZoneInfo("Asia/Shanghai")
        return service

    def _extract(self, service, sources, dept_map=None):
        items = service._extract_items(
            list(sources),
            dept_map
            or {
                "YSW409": ["运营一部"],
                "YSW416": ["运营二部"],
                "YSW418": ["运营三部"],
            },
            {},
            datetime(2026, 12, 16, 2, 10, tzinfo=ZoneInfo("Asia/Shanghai")),
        )
        service._mark_duplicates(items)
        return items

    def test_shared_source_fans_out_three_styles_with_filtered_copies(self) -> None:
        payload = _load_fixture()
        source = _fixture_item(payload)
        extracted = _shared_extracted(payload)

        class FakeReader:
            def extract(self, item: DriveItem):
                assert item.token == source.token
                return extracted

        service = self._service(FakeReader(), style_source_priority=PRIORITY)
        items = self._extract(service, [source])
        responsible = {
            "运营一部": [ResponsiblePerson("ou_1", "负责人一")],
            "运营二部": [ResponsiblePerson("ou_2", "负责人二")],
            "运营三部": [ResponsiblePerson("ou_3", "负责人三")],
        }
        # Re-run with responsible mapping to assert it follows the department.
        service2 = self._service(FakeReader(), style_source_priority=PRIORITY)
        items_with_people = service2._extract_items(
            [source],
            {
                "YSW409": ["运营一部"],
                "YSW416": ["运营二部"],
                "YSW418": ["运营三部"],
            },
            responsible,
            datetime(2026, 12, 16, 2, 10, tzinfo=ZoneInfo("Asia/Shanghai")),
        )
        service2._mark_duplicates(items_with_people)

        self.assertEqual([item.extracted.style_no for item in items], ["YSW409", "YSW416", "YSW418"])
        self.assertEqual([item.department for item in items], ["运营一部", "运营二部", "运营三部"])
        self.assertEqual(
            [item.planned_test_filename for item in items],
            ["YSW409尺寸表20261216", "YSW416尺寸表20261216", "YSW418尺寸表20261216"],
        )
        self.assertEqual(
            [[person.name for person in item.responsible_people] for item in items_with_people],
            [["负责人一"], ["负责人二"], ["负责人三"]],
        )
        self.assertEqual([item.action for item in items], ["新增", "新增", "新增"])
        self.assertTrue(all(item.extracted.style_nos == ["YSW409", "YSW416", "YSW418"] for item in items))
        self.assertTrue(all(item.source.token == source.token for item in items))
        self.assertTrue(all(item.duplicate_tokens == [] for item in items))
        self.assertEqual([item.extracted.cells["B1"] for item in items], ["YSW409", "YSW416", "YSW418"])
        self.assertEqual([item.extracted.deleted_source_rows for item in items], [[26, 27], [26, 27], [27]])
        for item in items:
            self.assertIn("来自共用尺寸页，按目标款号", item.reason)
            self.assertIn("过滤他款专属行", item.reason)
            self.assertIn("保守保留", item.reason)

    def test_missing_department_only_marks_that_style_abnormal(self) -> None:
        payload = _load_fixture()
        source = _fixture_item(payload)
        extracted = _shared_extracted(payload)

        class FakeReader:
            def extract(self, item: DriveItem):
                return extracted

        service = self._service(FakeReader(), style_source_priority=PRIORITY)
        items = service._extract_items(
            [source],
            {"YSW409": ["运营一部"], "YSW418": ["运营三部"]},
            {},
            datetime(2026, 12, 16, 2, 10, tzinfo=ZoneInfo("Asia/Shanghai")),
        )
        by_style = {item.extracted.style_no: item for item in items}
        self.assertEqual(by_style["YSW409"].action, "新增")
        self.assertEqual(by_style["YSW416"].action, "异常")
        self.assertIn("Base 未找到款号对应部门", by_style["YSW416"].reason)
        self.assertEqual(by_style["YSW418"].action, "新增")

    def test_configured_shared_source_wins_over_legacy_single_style_copies(self) -> None:
        payload = _load_fixture()
        shared_source = _fixture_item(payload)
        shared_extracted = _shared_extracted(payload)
        old409 = _old_source("old409token", "YSW409")
        old416 = _old_source("old416token", "YSW416")
        old418 = _old_source("old418token", "YSW418")

        class FakeReader:
            def extract(self, item: DriveItem):
                if item.token == shared_source.token:
                    return shared_extracted
                return _single_style_extracted(item.name[:6], item.name)

        service = self._service(FakeReader(), style_source_priority=PRIORITY)
        items = self._extract(service, [shared_source, old409, old416, old418])
        by_key = {(item.source.token, item.extracted.style_no): item for item in items}
        for style, old in (
            ("YSW409", old409),
            ("YSW416", old416),
            ("YSW418", old418),
        ):
            winner = by_key[(shared_source.token, style)]
            legacy = by_key[(old.token, style)]
            self.assertEqual(winner.action, "新增")
            self.assertEqual(winner.duplicate_tokens, [])
            self.assertEqual(legacy.action, "跳过")
            self.assertEqual(legacy.duplicate_tokens, [shared_source.token])
            self.assertIn("已配置现行共用来源", legacy.reason)
            self.assertIn("旧/非现行来源", legacy.reason)

    def test_unresolved_style_field_marks_preview_abnormal_with_reason(self) -> None:
        payload = _load_fixture()
        source = _fixture_item(payload)
        extracted = _shared_extracted(payload)
        broken = replace(
            extracted,
            rows=[
                ["款号", "YSW418-2026", *row[2:]] if index == 0 else row
                for index, row in enumerate(extracted.rows)
            ],
        )
        broken = replace(
            broken,
            cells={**broken.cells, "B1": "YSW418-2026"},
        )

        class FakeReader:
            def extract(self, item: DriveItem):
                return broken

        service = self._service(FakeReader(), style_source_priority=PRIORITY)
        items = self._extract(service, [source])
        self.assertTrue(all(item.action == "异常" for item in items))
        self.assertTrue(all("表头款号字段无法安全识别" in item.reason for item in items))
        self.assertTrue(
            all(
                item.extracted is not None
                and item.extracted.style_field_status == "unresolved"
                for item in items
            )
        )

    def test_missing_configured_source_does_not_fall_back_to_old_copy(self) -> None:
        old409 = _old_source("old409token", "YSW409")

        class FakeReader:
            def extract(self, item: DriveItem):
                return _single_style_extracted("YSW409", item.name)

        service = self._service(FakeReader(), style_source_priority=PRIORITY)
        items = self._extract(service, [old409], {"YSW409": ["运营一部"]})
        self.assertEqual(len(items), 1)
        self.assertEqual(items[0].action, "跳过")
        self.assertEqual(items[0].duplicate_tokens, [SHARED_TOKEN])
        self.assertIn("但该来源未出现在本次扫描", items[0].reason)

    def test_duplicate_preferred_token_is_explicitly_reported(self) -> None:
        payload = _load_fixture()
        shared_source = _fixture_item(payload)
        shared_extracted = _shared_extracted(payload)
        duplicate_source = replace(
            shared_source, token=f"{shared_source.token}-copy", name="共用工艺单副本"
        )

        class FakeReader:
            def extract(self, item: DriveItem):
                return shared_extracted

        service = self._service(FakeReader(), style_source_priority=PRIORITY)
        items = self._extract(service, [shared_source, duplicate_source])
        self.assertTrue(all(item.action == "跳过" for item in items))
        self.assertTrue(
            all("与另一共用来源并存，需确认现行来源" in item.reason for item in items)
        )
        self.assertEqual(
            {item.source.token for item in items},
            {shared_source.token, duplicate_source.token},
        )

    def test_unconfigured_style_duplicate_sources_still_skip(self) -> None:
        payload = _load_fixture()
        shared_source = _fixture_item(payload)
        shared_extracted = _shared_extracted(payload)
        old409 = _old_source("old409token", "YSW409")

        class FakeReader:
            def extract(self, item: DriveItem):
                if item.token == shared_source.token:
                    return shared_extracted
                return _single_style_extracted("YSW409", item.name)

        service = self._service(FakeReader(), style_source_priority={})
        items = self._extract(service, [shared_source, old409])
        by_key = {(item.source.token, item.extracted.style_no): item for item in items}
        for token in (shared_source.token, old409.token):
            item = by_key[(token, "YSW409")]
            self.assertEqual(item.action, "跳过")
            self.assertIn("同款号 YSW409 存在多个来源，优先级待确认", item.reason)
        self.assertEqual(by_key[(shared_source.token, "YSW409")].duplicate_tokens, [old409.token])
        self.assertEqual(by_key[(shared_source.token, "YSW416")].action, "新增")
        self.assertEqual(by_key[(shared_source.token, "YSW418")].action, "新增")

    def test_competing_shared_source_fails_closed(self) -> None:
        payload = _load_fixture()
        shared_source = _fixture_item(payload)
        shared_extracted = _shared_extracted(payload)
        other_source = _fixture_item(payload)
        other_source = replace(other_source, token="other_shared", name="其他共用工艺单")
        other_extracted = replace(shared_extracted, revision="88")

        class FakeReader:
            def extract(self, item: DriveItem):
                return shared_extracted if item.token == shared_source.token else other_extracted

        service = self._service(FakeReader(), style_source_priority=PRIORITY)
        items = self._extract(service, [shared_source, other_source])
        for style in ("YSW409", "YSW416", "YSW418"):
            winner = next(
                item for item in items
                if item.source.token == shared_source.token and item.extracted.style_no == style
            )
            other = next(
                item for item in items
                if item.source.token == other_source.token and item.extracted.style_no == style
            )
            self.assertEqual(winner.action, "跳过")
            self.assertEqual(other.action, "跳过")
            self.assertIn("另一共用来源并存", winner.reason)
            self.assertIn("需确认现行来源", other.reason)
            self.assertEqual(winner.duplicate_tokens, [other_source.token])
            self.assertEqual(other.duplicate_tokens, [shared_source.token])

    def test_ordinary_single_style_source_is_unchanged(self) -> None:
        source = _old_source("single416", "YSW416")
        single = _single_style_extracted("YSW416", source.name)

        class FakeReader:
            def extract(self, item: DriveItem):
                return single

        service = self._service(FakeReader())
        items = self._extract(service, [source], {"YSW416": ["运营二部"]})
        self.assertEqual(len(items), 1)
        item = items[0]
        self.assertEqual(item.action, "新增")
        self.assertIs(item.extracted, single)
        self.assertEqual(item.extracted.deleted_source_rows, [])
        self.assertEqual(item.extracted.cell_overrides, {})
        self.assertEqual(item.reason, "")

    def test_per_style_baseline_and_sync_state_are_isolated(self) -> None:
        payload = _load_fixture()
        source = _fixture_item(payload)
        extracted = _shared_extracted(payload)
        variants = {style: build_style_variant(extracted, style) for style in ("YSW409", "YSW416", "YSW418")}

        class FakeReader:
            def extract(self, item: DriveItem):
                return extracted

        service = self._service(FakeReader(), style_source_priority=PRIORITY)
        store = service.store
        store.begin_run("prior-run", "2026-12-15T02:00:00+08:00")
        items409 = _make_item(source, variants["YSW409"])
        items416 = _make_item(source, variants["YSW416"])
        store.save_item("prior-run", "2026-12-15T02:01:00+08:00", items409)
        store.save_item("prior-run", "2026-12-15T02:01:01+08:00", items416)
        store.finish_run("prior-run", "2026-12-15T02:01:02+08:00", 1, 0)
        store.mark_synced(
            "prior-run",
            "2026-12-15T02:02:00+08:00",
            items409,
            target_token="target409",
            target_name="YSW409尺寸表20261215",
        )
        store.mark_synced(
            "prior-run",
            "2026-12-15T02:02:01+08:00",
            items416,
            target_token="target416",
            target_name="YSW416尺寸表20261215",
        )
        # Observations and synced states are keyed by (source_token, style_no):
        # saving 416 after 409 must not hide 409, and mark_synced for 416 must
        # not overwrite 409's target.
        self.assertEqual(store.latest(source.token, "YSW409").content_hash, variants["YSW409"].content_hash)
        self.assertEqual(store.latest(source.token, "YSW416").content_hash, variants["YSW416"].content_hash)
        self.assertIsNone(store.latest(source.token, "YSW418"))
        self.assertEqual(store.latest_synced(source.token, "YSW409").content_hash, variants["YSW409"].content_hash)
        self.assertEqual(store.latest_synced(source.token, "YSW416").content_hash, variants["YSW416"].content_hash)
        self.assertIsNone(store.latest_synced(source.token, "YSW418"))

        current = self._extract(service, [source])
        by_style = {item.extracted.style_no: item for item in current}
        self.assertEqual(by_style["YSW409"].action, "无变化")
        self.assertEqual(by_style["YSW416"].action, "无变化")
        self.assertEqual(by_style["YSW418"].action, "新增")

    def test_report_and_writer_chain_resolve_each_style_csv_independently(self) -> None:
        payload = _load_fixture()
        source = _fixture_item(payload)
        extracted = _shared_extracted(payload)
        items = [
            _make_item(
                source,
                build_style_variant(extracted, style_no),
                filename=f"{style_no}尺寸表20261216",
            )
            for style_no in ("YSW409", "YSW416", "YSW418")
        ]
        with tempfile.TemporaryDirectory() as directory:
            output_root = Path(directory)
            run = ScanRun(
                run_id="shared-run",
                started_at="2026-12-16T02:10:00+08:00",
                finished_at="2026-12-16T02:11:00+08:00",
                items=items,
                inventory_count=1,
                excluded_count=0,
            )
            json_path, markdown_path = write_reports(run, output_root)
            item_dir = output_root / "shared-run" / "items"
            expected_rows = {"YSW409": 41, "YSW416": 41, "YSW418": 42}
            for style_no in ("YSW409", "YSW416", "YSW418"):
                csv_path = item_dir / preview_csv_name(style_no, source.token)
                self.assertTrue(csv_path.is_file())
                with csv_path.open(encoding="utf-8", newline="") as handle:
                    csv_rows = list(csv.reader(handle))
                self.assertEqual(len(csv_rows), expected_rows[style_no])
                self.assertEqual(csv_rows[0][1], style_no)
                flattened = [cell for row in csv_rows for cell in row]
                self.assertFalse(any("YSW999专用领口贴边" in cell for cell in flattened))
                if style_no == "YSW418":
                    self.assertIn("YSW418专用侧拼条宽", flattened)
                else:
                    self.assertNotIn("YSW418专用侧拼条宽", flattened)
                self.assertIn("参考YSW777尺寸表附件", flattened)
            self.assertEqual(
                sorted(path.name for path in item_dir.glob("*.csv")),
                ["YSW409-shared_fixture_book.csv", "YSW416-shared_fixture_book.csv", "YSW418-shared_fixture_book.csv"],
            )
            report = json.loads(json_path.read_text(encoding="utf-8"))
            self.assertEqual(
                [item["extracted"]["style_no"] for item in report["items"]],
                ["YSW409", "YSW416", "YSW418"],
            )
            self.assertEqual(
                report["items"][0]["extracted"]["style_nos"],
                ["YSW409", "YSW416", "YSW418"],
            )
            self.assertEqual(
                [item["extracted"]["deleted_source_rows"] for item in report["items"]],
                [[26, 27], [26, 27], [27]],
            )
            self.assertEqual(report["items"][0]["extracted"]["cell_overrides"], {"B1": "YSW409"})
            self.assertEqual(report["items"][2]["extracted"]["cell_overrides"], {})
            self.assertEqual(len(report["items"][0]["extracted"]["filtered_rows"]), 2)
            self.assertEqual(len(report["items"][0]["extracted"]["retained_style_mentions"]), 2)
            markdown = markdown_path.read_text(encoding="utf-8")
            self.assertIn("共用尺寸页按款过滤记录", markdown)
            self.assertIn("YSW418专用侧拼条宽", markdown)
            self.assertIn("参考YSW777尺寸表附件", markdown)
            self.assertNotIn("整页原样复制", markdown)
            for index, style_no in enumerate(("YSW409", "YSW416", "YSW418")):
                rows_by_title = _page_rows_from_csvs(
                    item_dir, report["items"][index]["extracted"], source.token
                )
                self.assertEqual(len(rows_by_title["尺寸表"]), expected_rows[style_no])
                self.assertEqual(rows_by_title["尺寸表"][0][1], style_no)


class RoundThreeReportAndWriterTests(unittest.TestCase):
    def test_report_exposes_style_field_audit_and_companion_counts(self) -> None:
        payload = _load_fixture()
        source = _fixture_item(payload)
        extracted = _shared_extracted(payload)
        broken = replace(
            extracted,
            rows=[
                ["款号", "YSW418-2026", *row[2:]] if index == 0 else row
                for index, row in enumerate(extracted.rows)
            ],
            cells={**extracted.cells, "B1": "YSW418-2026"},
        )
        item = _make_item(source, build_style_variant(broken, "YSW409"))
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory)
            run = ScanRun(
                run_id="round3-audit",
                started_at="2026-12-16T02:10:00+08:00",
                finished_at="2026-12-16T02:11:00+08:00",
                items=[item],
                inventory_count=1,
                excluded_count=0,
            )
            _json_path, markdown_path = write_reports(run, output)
            text = markdown_path.read_text(encoding="utf-8")
            self.assertIn("表头款号字段状态：`unresolved`", text)
            self.assertIn("表头款号字段待确认原因", text)

    def test_report_records_companion_counts_for_multi_page_style(self) -> None:
        payload = _load_fixture()
        source = _fixture_item(payload)
        extracted = _shared_extracted(payload)
        companion = build_companion_sheet(
            title="尺码表",
            parsed_rows=[(1, ["尺码", "S"])],
            merged_cells_count=2,
            image_count=1,
        )
        item = _make_item(
            source,
            replace(build_style_variant(extracted, "YSW409"), companion=companion),
        )
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory)
            run = ScanRun(
                run_id="round3-companion-audit",
                started_at="2026-12-16T02:10:00+08:00",
                finished_at="2026-12-16T02:11:00+08:00",
                items=[item],
                inventory_count=1,
                excluded_count=0,
            )
            _json_path, markdown_path = write_reports(run, output)
            text = markdown_path.read_text(encoding="utf-8")
            ext = item.extracted
            expected_merges = (
                ext.merged_cells_count
                + companion.merged_cells_count
                + sum(sheet.merged_cells_count for sheet in ext.extra_sheets)
            )
            expected_images = (
                ext.image_count
                + companion.image_count
                + sum(sheet.image_count for sheet in ext.extra_sheets)
            )
            self.assertIn("保留页源统计", text)
            self.assertIn(f"合并单元格 {expected_merges}", text)
            self.assertIn(f"图片 {expected_images}", text)

    def test_style_field_warning_does_not_emit_shared_filter_for_single_style(self) -> None:
        from size_sheet_preview.test_writer import _shared_filter_audit

        single = _make_item(_fixture_item(_load_fixture()), _single_style_extracted("YSW416"))
        self.assertIsNone(_shared_filter_audit(single.to_dict()))


class SharedWriterEndToEndTests(unittest.TestCase):
    """Writer end-to-end with the real trim/delete/cell-write/verify/prune path."""

    RUN_ID = "shared-writer-run"
    DEPT1 = "运营一部（童装1部）"
    DEPT2 = "运营二部（童装2部）"

    def _world(self, directory: Path):
        payload = _load_fixture()
        source_item = _fixture_item(payload)
        extracted = _shared_extracted(payload)
        cli = StatefulFakeCLI()
        token = source_item.token
        sheets = []
        for sheet in payload["workbook"]["sheets"]:
            sheet_id = sheet["sheet_id"]
            title = sheet["title"]
            grid = payload["rows"][sheet_id]
            sheets.append(
                {
                    "sheet_id": sheet_id,
                    "title": title,
                    "row_count": len(grid),
                    "column_count": len(grid[0]) if grid else 0,
                    "float_image_count": 1 if sheet_id == "size" else 0,
                    "merged_cells_count": 3 if sheet_id == "size" else 0,
                }
            )
            cli.grids[(token, sheet_id)] = [list(row) for row in grid]
        cli.workbooks[token] = {"revision": "77", "sheets": sheets}

        class FakeReader:
            def extract(self, item: DriveItem):
                return extracted

        service = PreviewService.__new__(PreviewService)
        temp_state = tempfile.TemporaryDirectory()
        self.addCleanup(temp_state.cleanup)
        store = SnapshotStore(Path(temp_state.name) / "state.sqlite3")
        self.addCleanup(store.close)
        service.config = SimpleNamespace(
            concurrency=1,
            source=SimpleNamespace(style_source_priority=PRIORITY),
            targets=SimpleNamespace(
                department_folders={self.DEPT1: "formal1", self.DEPT2: "formal2"}
            ),
        )
        service.reader = FakeReader()
        service.store = store
        service.timezone = ZoneInfo("Asia/Shanghai")
        started = datetime(2026, 12, 16, 2, 10, tzinfo=ZoneInfo("Asia/Shanghai"))
        items = service._extract_items(
            [source_item],
            {
                "YSW409": [self.DEPT1],
                "YSW416": [self.DEPT1],
                "YSW418": [self.DEPT2],
            },
            {},
            started,
        )
        service._mark_duplicates(items)
        run = ScanRun(
            run_id=self.RUN_ID,
            started_at=started.isoformat(),
            finished_at="2026-12-16T02:11:00+08:00",
            items=items,
            inventory_count=1,
            excluded_count=0,
        )
        json_path, _markdown_path = write_reports(run, directory)
        return cli, json_path, directory / "manifests", payload

    @staticmethod
    def _grid(cli: StatefulFakeCLI, token: str) -> list[list[str]]:
        workbook = cli.workbooks[token]
        sheet = next(sheet for sheet in workbook["sheets"] if sheet["sheet_id"].startswith(token))
        return cli.grids[(token, sheet["sheet_id"])]

    def test_failed_trim_reports_failure_stage(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            cli, report_path, manifest_dir, _payload = self._world(Path(directory))
            original_preflight = cli.preflight

            def failing_preflight(*args, **kwargs):
                raise RuntimeError("simulated preflight failure")

            cli.preflight = failing_preflight
            self.addCleanup(setattr, cli, "preflight", original_preflight)
            writer = DepartmentTestWriter(cli, "fake.feishu.cn", "Asia/Shanghai")
            _manifest, results = writer.write(
                report_path, self.DEPT1, "folder-token", "尺寸表", manifest_dir
            )
            self.assertEqual([row["status"] for row in results], ["failed", "failed"])
            self.assertEqual([row["failure_stage"] for row in results], ["copy_trim", "copy_trim"])
            self.assertIn("simulated preflight failure", results[0]["error"])

    def test_same_and_cross_department_writes_filtered_copies_and_verifies(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            cli, report_path, manifest_dir, payload = self._world(Path(directory))
            writer = DepartmentTestWriter(cli, "fake.feishu.cn", "Asia/Shanghai")
            _manifest1, results1 = writer.write(
                report_path, self.DEPT1, "folder-token", "尺寸表", manifest_dir
            )
            # YSW409 and YSW416 share one department: two independent dated
            # files must be created with per-style content and readback.
            self.assertEqual([item["style_no"] for item in results1], ["YSW409", "YSW416"])
            self.assertEqual([item["status"] for item in results1], ["created", "created"])
            self.assertEqual([item["verified_rows"] for item in results1], [41, 41])
            self.assertEqual(len({item["target_token"] for item in results1}), 2)
            self.assertEqual(
                sorted(file["name"] for file in cli.folder_files),
                ["YSW409尺寸表20261216", "YSW416尺寸表20261216"],
            )
            manifest = json.loads(_manifest1.read_text(encoding="utf-8"))
            self.assertEqual(len(manifest["items"]), 2)
            for result, style_no in zip(results1, ("YSW409", "YSW416")):
                target_token = result["target_token"]
                grid = self._grid(cli, target_token)
                self.assertEqual(len(grid), 41)
                self.assertEqual(grid[0][1], style_no)
                flattened = [cell for row in grid for cell in row]
                self.assertNotIn("YSW418专用侧拼条宽", flattened)
                self.assertNotIn("YSW999专用领口贴边仅作工艺参考，不属于共用款号", flattened)
                self.assertIn("参考YSW777尺寸表附件", flattened)
                self.assertTrue(all("裁床要求" not in cell for cell in flattened))
                self.assertEqual(
                    len(cli.workbooks[target_token]["sheets"]), 1,
                )
                self.assertEqual(result["shared_filter"]["deleted_source_rows"], [26, 27])
                self.assertEqual(
                    [row["row_number"] for row in result["shared_filter"]["filtered_rows"]],
                    [26, 27],
                )
                self.assertIn(
                    "YSW418专用侧拼条宽",
                    result["shared_filter"]["filtered_rows"][0]["text"],
                )
                self.assertIn(
                    "YSW999专用领口贴边",
                    result["shared_filter"]["filtered_rows"][1]["text"],
                )
                self.assertEqual(
                    result["shared_filter"]["cell_overrides"], {"B1": style_no}
                )

            # Cross-department YSW418: own exclusive row stays, YSW999 row and
            # boundary/footer are gone; the run reads back 42 rows.
            _manifest2, results2 = writer.write(
                report_path, self.DEPT2, "folder-token", "尺寸表", manifest_dir
            )
            self.assertEqual([item["style_no"] for item in results2], ["YSW418"])
            self.assertEqual(results2[0]["status"], "created")
            self.assertEqual(results2[0]["verified_rows"], 42)
            grid418 = self._grid(cli, results2[0]["target_token"])
            self.assertEqual(len(grid418), 42)
            self.assertEqual(grid418[0][1], "YSW418")
            flattened418 = [cell for row in grid418 for cell in row]
            self.assertIn("YSW418专用侧拼条宽", flattened418)
            self.assertNotIn("YSW999专用领口贴边仅作工艺参考，不属于共用款号", flattened418)
            self.assertEqual(
                sorted(file["name"] for file in cli.folder_files),
                [
                    "YSW409尺寸表20261216",
                    "YSW416尺寸表20261216",
                    "YSW418尺寸表20261216",
                ],
            )

            # Same-day rerun reuses each verified target without recreating or
            # wiping siblings; statuses are existing_verified.
            before_tokens = {item["style_no"]: item["target_token"] for item in results1}
            _manifest3, repeated = writer.write(
                report_path, self.DEPT1, "folder-token", "尺寸表", manifest_dir
            )
            self.assertEqual([item["status"] for item in repeated], ["existing_verified", "existing_verified"])
            self.assertEqual(
                {item["style_no"]: item["target_token"] for item in repeated},
                before_tokens,
            )
            self.assertEqual(len(cli.folder_files), 3)

    def test_historical_prune_is_scoped_to_the_written_style(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            cli, report_path, manifest_dir, _payload = self._world(Path(directory))
            # Pre-existing older copies for YSW409 (stale) and YSW418 (must
            # not be touched when YSW409/YSW416 are written).
            for token, name in (
                ("old409", "YSW409尺寸表20261215"),
                ("old418", "YSW418尺寸表20261215"),
            ):
                cli.workbooks[token] = {
                    "revision": "1",
                    "sheets": [
                        {
                            "sheet_id": f"{token}-size",
                            "title": "尺寸表1.0",
                            "row_count": 2,
                            "column_count": 9,
                            "float_image_count": 0,
                        }
                    ],
                }
                cli.grids[(token, f"{token}-size")] = [
                    ["款号", "STALE"] + [""] * 7,
                    ["old", "", "", "", "", "", "", "", ""],
                ]
                cli.folder_files.append(
                    {
                        "name": name,
                        "token": token,
                        "type": "sheet",
                        "url": f"https://fake/sheets/{token}",
                    }
                )
            writer = DepartmentTestWriter(cli, "fake.feishu.cn", "Asia/Shanghai")
            _manifest, results = writer.write(
                report_path, self.DEPT1, "folder-token", "尺寸表", manifest_dir
            )
            # YSW409 had an older copy and is updated/pruned; YSW416 is new.
            self.assertEqual([item["status"] for item in results], ["updated", "created"])
            by_style = {item["style_no"]: item for item in results}
            self.assertEqual(
                [entry["name"] for entry in by_style["YSW409"]["removed_old_versions"]],
                ["YSW409尺寸表20261215"],
            )
            self.assertEqual(
                [entry["name"] for entry in by_style["YSW416"]["removed_old_versions"]],
                [],
            )
            names = sorted(file["name"] for file in cli.folder_files)
            self.assertIn("YSW418尺寸表20261215", names)
            self.assertNotIn("YSW409尺寸表20261215", names)
            self.assertIn("old409", cli.trash)
            self.assertNotIn("old418", cli.trash)

    def test_repairing_already_filtered_target_does_not_delete_rows_again(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            cli, report_path, manifest_dir, _payload = self._world(Path(directory))
            writer = DepartmentTestWriter(cli, "fake.feishu.cn", "Asia/Shanghai")
            _manifest, results = writer.write(
                report_path, self.DEPT1, "folder-token", "尺寸表", manifest_dir
            )
            target = next(item for item in results if item["style_no"] == "YSW409")
            target_token = target["target_token"]
            # Simulate repair_existing on an already-filtered target with a
            # stray sheet: trim must not apply row deletions a second time.
            cli.workbooks[target_token]["sheets"].append(
                {
                    "sheet_id": f"{target_token}-stray",
                    "title": "大货BOM",
                    "row_count": 2,
                    "column_count": 2,
                }
            )
            cli.grids[(target_token, f"{target_token}-stray")] = [["a", "b"], ["c", "d"]]
            _manifest2, repaired = writer.write(
                report_path,
                self.DEPT1,
                "folder-token",
                "尺寸表",
                manifest_dir,
                repair_existing=True,
            )
            by_style = {item["style_no"]: item for item in repaired}
            self.assertEqual(by_style["YSW409"]["status"], "repaired")
            self.assertEqual(len(self._grid(cli, target_token)), 41)
            self.assertEqual(self._grid(cli, target_token)[0][1], "YSW409")


if __name__ == "__main__":
    unittest.main()

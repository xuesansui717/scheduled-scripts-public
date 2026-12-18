from __future__ import annotations

import csv
import json
from io import StringIO
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch

from size_sheet_preview.test_writer import (
    DepartmentTestWriter,
    TargetContentMismatch,
    TestWriteError,
    TestWriteLarkCLI,
    _column_from_range,
    _compare_rows_allowing_imported_images,
    _plan_version_prune,
    _versioned_targets,
)
from size_sheet_preview.sheet_naming import assess_sheet_naming


def _annotated_csv(rows: list[list[str]], start_row: int = 1) -> str:
    buffer = StringIO()
    for offset, cells in enumerate(rows):
        buffer.write(f"[row={start_row + offset}] ")
        csv.writer(buffer).writerow(cells)
    return buffer.getvalue()


def _write_item_csv(
    directory: Path,
    rows: list[list[str]],
    companion_rows: list[list[str]] | None = None,
    style_no: str = "AR007F27",
    source_token: str = "source",
    extra_rows: list[list[list[str]]] | None = None,
) -> None:
    with (directory / f"{style_no}-{source_token}.csv").open("w", encoding="utf-8", newline="") as handle:
        csv.writer(handle).writerows(rows)
    if companion_rows is not None:
        with (directory / f"{style_no}-{source_token}-companion.csv").open(
            "w", encoding="utf-8", newline=""
        ) as handle:
            csv.writer(handle).writerows(companion_rows)
    for index, extra_csv_rows in enumerate(extra_rows or []):
        with (directory / f"{style_no}-{source_token}-extra-{index}.csv").open(
            "w", encoding="utf-8", newline=""
        ) as handle:
            csv.writer(handle).writerows(extra_csv_rows)


def _extracted_payload(
    *,
    with_companion: bool = True,
    companion: dict | None = None,
    extra_sheets: list[dict] | None = None,
) -> dict:
    extracted = {
        "style_no": "AR007F27",
        "alias": "2026-11-24退改更新尺寸表",
        "boundary_row": 12,
        "copy_range": "A1:P11",
        # Fresh reports always carry the extra-sheet list, even when empty.
        "extra_sheets": list(extra_sheets or []),
    }
    if with_companion:
        extracted["companion"] = {
            "title": "尺码表",
            "copy_range": "A1:D2",
            "rows": [["尺码", "S", "M", "L"], ["胸围", "90", "94", "98"]],
            "merged_cells_count": 0,
            "image_count": 0,
            **(companion or {}),
        }
    return extracted


def _mixed_workbook(*, with_companion: bool = True, sheets: list[dict] | None = None) -> dict:
    if sheets is None:
        sheets = [
            {"sheet_id": "order", "title": "下单表", "row_count": 10},
            {"sheet_id": "size", "title": "2026-11-24退改更新尺寸表", "row_count": 40},
            {"sheet_id": "chart", "title": "尺码表", "row_count": 30, "column_count": 8},
            {"sheet_id": "bom", "title": "大货BOM", "row_count": 50},
        ]
        if not with_companion:
            sheets = [sheet for sheet in sheets if sheet["sheet_id"] != "chart"]
    return {"revision": "41", "sheets": sheets}


def _column_index(letters: str) -> int:
    result = 0
    for letter in letters:
        result = result * 26 + ord(letter) - 64
    return result


def _annotated_csv_slice(rows: list[list[str]], a1_range: str) -> str:
    """Range-aware fake csv-get: honors the requested A1 range like the real
    API and enforces the sheet's actual column width, so a read that skips
    columns (including AA and beyond) cannot silently pass."""
    first_part, _, last_part = a1_range.partition(":")
    first_row = int(first_part[1:])
    last_letters = "".join(character for character in last_part if character.isalpha())
    last_row = int("".join(character for character in last_part if character.isdigit()))
    last_column = _column_index(last_letters)
    sheet_width = max((len(row) for row in rows), default=0)
    if last_column > sheet_width:
        raise AssertionError(
            f"fake csv_get {a1_range} exceeds sheet width {sheet_width}"
        )
    subset: list[list[str]] = []
    for row_number in range(first_row, last_row + 1):
        row = list(rows[row_number - 1]) if row_number <= len(rows) else []
        row = row[:last_column]
        row.extend([""] * (last_column - len(row)))
        subset.append(row)
    return _annotated_csv(subset, first_row)


class TestWriterSafetyTests(unittest.TestCase):
    def test_range_column_parser(self) -> None:
        self.assertEqual(_column_from_range("A1:P31"), "P")

    def test_destructive_operation_rejects_source_token(self) -> None:
        client = TestWriteLarkCLI()
        with self.assertRaises(TestWriteError):
            client.delete_rows("source-token", "sheet-id", "32:46")

    def test_dispimg_formula_may_become_blank_after_xlsx_import(self) -> None:
        converted, differences = _compare_rows_allowing_imported_images(
            [["款号", "YSW505"], ['=DISPIMG("ID_1",1)', "120"]],
            [["款号", "YSW505"], ["", "120"]],
        )
        self.assertEqual(converted, 1)
        self.assertEqual(differences, [])

    def test_dispimg_formula_may_become_name_error_after_xlsx_import(self) -> None:
        converted, differences = _compare_rows_allowing_imported_images(
            [["款号", "YSS002"], ['=DISPIMG("ID_1",1)', "120"]],
            [["款号", "YSS002"], ["#NAME?", "120"]],
        )
        self.assertEqual(converted, 1)
        self.assertEqual(differences, [])

    def test_non_image_difference_remains_an_error(self) -> None:
        converted, differences = _compare_rows_allowing_imported_images(
            [["款号", "YSW505"], ["胸围", "120"]],
            [["款号", "YSW505"], ["胸围", "121"]],
        )
        self.assertEqual(converted, 0)
        self.assertEqual(differences, [(2, 2, "120", "121")])

    def test_excel_date_serial_matches_feishu_date_display(self) -> None:
        converted, differences = _compare_rows_allowing_imported_images(
            [["日期", "45763"]],
            [["日期", "4月16日"]],
        )
        self.assertEqual(converted, 0)
        self.assertEqual(differences, [])

    def test_numeric_and_percent_display_formats_match(self) -> None:
        converted, differences = _compare_rows_allowing_imported_images(
            [["数量", "150.0 "], ["比例", "0.08"]],
            [["数量", "150"], ["比例", "8%"]],
        )
        self.assertEqual(converted, 0)
        self.assertEqual(differences, [])

    def test_trim_unhides_hidden_sheets_before_deleting_them(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = {
            "sheets": [
                {"sheet_id": "size", "title": "尺寸表", "row_count": 20, "is_hidden": True},
                {"sheet_id": "bom", "title": "BOM", "row_count": 20, "is_hidden": False},
            ]
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        extracted = {
            "alias": "尺寸表",
            "boundary_row": 10,
            "copy_range": "A1:P9",
        }
        with patch.object(writer, "_verify", return_value={}):
            writer._trim_new_copy("copy", extracted)
        cli.unhide_sheet.assert_called_once_with("copy", "size")
        cli.delete_sheet.assert_called_once_with("copy", "bom")

    def test_explicit_repair_repairs_existing_structurally_invalid_copy(self) -> None:
        cli = Mock()
        cli.owned_copy_tokens = set()
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        item = {
            "source": {"token": "source", "item_type": "sheet"},
            "extracted": {"style_no": "KY001", "alias": "尺寸表", "companion": None, "extra_sheets": []},
            "planned_test_filename": "KY001尺寸表20260724",
        }
        with tempfile.TemporaryDirectory() as directory:
            with (
                patch.object(
                    writer,
                    "_verify",
                    side_effect=[TargetContentMismatch("Target copy still has 2 worksheets"), {}],
                ),
                patch.object(writer, "_trim_new_copy") as trim,
            ):
                result = writer._write_one(
                    item,
                    Path(directory),
                    "folder",
                    {"KY001尺寸表20260724": [{"token": "existing", "type": "sheet"}]},
                    repair_existing=True,
                )
        self.assertEqual(result["status"], "repaired")
        trim.assert_called_once()
        called_item, called_extracted, called_plan = trim.call_args.args
        self.assertEqual(called_item, "existing")
        self.assertIs(called_extracted, item["extracted"])
        assert called_plan is not None
        self.assertEqual(called_plan.target_titles, ("尺寸表1.0",))
        self.assertIn("existing", cli.owned_copy_tokens)

    def test_versioned_targets_find_latest_same_style_only(self) -> None:
        targets = _versioned_targets(
            {
                "YP639尺寸表20260720": [{"token": "older", "type": "sheet"}],
                "YP639尺寸表20260721": [{"token": "newer", "type": "sheet"}],
                "YP639尺寸表草稿": [{"token": "draft", "type": "sheet"}],
                "YP640尺寸表20260721": [{"token": "other", "type": "sheet"}],
            },
            "YP639",
        )
        self.assertEqual(
            targets,
            [
                ("YP639尺寸表20260721", {"token": "newer", "type": "sheet"}),
                ("YP639尺寸表20260720", {"token": "older", "type": "sheet"}),
            ],
        )

    def test_versioned_targets_ignore_lookalike_names_and_non_sheet_items(self) -> None:
        """Only exact ``<style>尺寸表YYYYMMDD`` sheet items are versioned
        targets; lookalike names with extra text, manual backups and folders
        must never be verified, updated or pruned."""
        targets = _versioned_targets(
            {
                # Extra text before the date or between style and suffix.
                "YP639-旧尺寸表20260721": [{"token": "lookalike", "type": "sheet"}],
                "YP639尺寸表20260721备份": [{"token": "suffixed", "type": "sheet"}],
                "YP639尺寸表20260721 ": [{"token": "trailing-space", "type": "sheet"}],
                # Exact-name manual backup and folder are preserved.
                "YP639尺寸表20260720": [{"token": "manual-xlsx", "type": "file"}],
                "YP639尺寸表20260719": [{"token": "folder", "type": "folder"}],
            },
            "YP639",
        )
        self.assertEqual(targets, [])

    def test_plan_version_prune_keeps_newest_dated_copy(self) -> None:
        groups, conflicts = _plan_version_prune(
            [
                {"name": "YP639尺寸表20260720", "token": "older", "type": "sheet"},
                {"name": "YP639尺寸表20260721", "token": "newest", "type": "sheet"},
                {"name": "YP639尺寸表草稿", "token": "draft", "type": "sheet"},
                {"name": "YP640尺寸表20260719", "token": "other", "type": "sheet"},
                {"name": "资料", "token": "folder", "type": "folder"},
            ]
        )
        self.assertEqual(conflicts, [])
        self.assertEqual(len(groups), 1)
        self.assertEqual(groups[0]["style_no"], "YP639")
        self.assertEqual(groups[0]["keep"]["token"], "newest")
        self.assertEqual(
            [row["token"] for row in groups[0]["remove"]],
            ["older"],
        )

    def test_plan_version_prune_reports_duplicate_names_without_deleting(self) -> None:
        groups, conflicts = _plan_version_prune(
            [
                {"name": "YP639尺寸表20260721", "token": "one", "type": "sheet"},
                {"name": "YP639尺寸表20260721", "token": "two", "type": "sheet"},
            ]
        )
        self.assertEqual(groups, [])
        self.assertEqual(len(conflicts), 1)
        self.assertEqual(conflicts[0]["style_no"], "YP639")

    def test_update_prunes_all_older_versions_after_verification(self) -> None:
        cli = Mock()
        cli.copy_sheet.return_value = {
            "token": "new-copy",
            "url": "https://example.feishu.cn/sheets/new-copy",
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        item = {
            "source": {"token": "source", "item_type": "sheet"},
            "extracted": {"style_no": "YP639", "alias": "尺寸表", "companion": None, "extra_sheets": []},
            "planned_test_filename": "YP639尺寸表20260722",
        }
        with tempfile.TemporaryDirectory() as directory:
            with (
                patch.object(
                    writer,
                    "_verify",
                    side_effect=[
                        TargetContentMismatch("content changed"),
                        {"verified_range": "A1:S33"},
                    ],
                ),
                patch.object(writer, "_trim_new_copy"),
            ):
                result = writer._write_one(
                    item,
                    Path(directory),
                    "folder",
                    {
                        "YP639尺寸表20260721": [{"token": "older-one", "type": "sheet"}],
                        "YP639尺寸表20260720": [{"token": "older-two", "type": "sheet"}],
                    },
                )
        self.assertEqual(result["status"], "updated")
        self.assertEqual(
            [row["token"] for row in result["removed_old_versions"]],
            ["older-one", "older-two"],
        )
        deleted = [call.args[0] for call in cli.delete_file.call_args_list]
        self.assertEqual(deleted, ["older-one", "older-two"])

    def test_historical_matching_target_is_verified_without_new_copy(self) -> None:
        cli = Mock()
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        item = {
            "source": {"token": "source", "item_type": "sheet"},
            "extracted": {"style_no": "YP639", "alias": "尺寸表", "companion": None, "extra_sheets": []},
            "planned_test_filename": "YP639尺寸表20260722",
        }
        verification = {"verified_range": "A1:S33"}
        with tempfile.TemporaryDirectory() as directory:
            with patch.object(writer, "_verify", return_value=verification):
                result = writer._write_one(
                    item,
                    Path(directory),
                    "folder",
                    {
                        "YP639尺寸表20260721": [
                            {
                                "token": "existing",
                                "type": "sheet",
                                "url": "https://example.feishu.cn/sheets/existing",
                            }
                        ]
                    },
                )
        self.assertEqual(result["status"], "unchanged_verified")
        self.assertEqual(result["target_token"], "existing")
        cli.copy_sheet.assert_not_called()

    def test_historical_mismatch_creates_today_update_copy(self) -> None:
        cli = Mock()
        cli.copy_sheet.return_value = {
            "token": "new-copy",
            "url": "https://example.feishu.cn/sheets/new-copy",
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        item = {
            "source": {"token": "source", "item_type": "sheet"},
            "extracted": {"style_no": "YP639", "alias": "尺寸表", "companion": None, "extra_sheets": []},
            "planned_test_filename": "YP639尺寸表20260722",
        }
        with tempfile.TemporaryDirectory() as directory:
            with (
                patch.object(
                    writer,
                    "_verify",
                    side_effect=[
                        TargetContentMismatch("content changed"),
                        {"verified_range": "A1:S33"},
                    ],
                ),
                patch.object(writer, "_trim_new_copy"),
            ):
                result = writer._write_one(
                    item,
                    Path(directory),
                    "folder",
                    {"YP639尺寸表20260721": [{"token": "existing", "type": "sheet"}]},
                )
        self.assertEqual(result["status"], "updated")
        self.assertEqual(result["target_token"], "new-copy")
        cli.copy_sheet.assert_called_once_with("source", "folder", "YP639尺寸表20260722")


class PlannedNameSheetOnlyTests(unittest.TestCase):
    """The planned-name lookup may only reuse real sheet items. A folder or
    an upload sharing the name must neither block a valid sheet nor be handed
    to workbook/cell APIs as a workbook token."""

    @staticmethod
    def _item() -> dict:
        extracted = _extracted_payload(with_companion=False)
        extracted["companion"] = None
        return {
            "source": {"token": "source", "item_type": "sheet"},
            "extracted": extracted,
            "planned_test_filename": "AR007F27尺寸表20261205",
        }

    def test_upload_with_same_name_does_not_block_valid_sheet(self) -> None:
        cli = Mock()
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        existing = {
            "AR007F27尺寸表20261205": [
                {"token": "upload", "type": "file"},
                {"token": "today-sheet", "type": "sheet"},
            ]
        }
        with tempfile.TemporaryDirectory() as directory:
            with (
                patch.object(
                    writer,
                    "_migrate_target_sheet_names",
                    return_value={
                        "workbook": {"sheets": [{"title": "尺寸表1.0-2026.11.24"}]}
                    },
                ) as migrate,
                patch.object(
                    writer,
                    "_verify_resolved_content",
                    return_value={"verified_range": "A1:P11"},
                ) as verify,
            ):
                result = writer._write_one(self._item(), Path(directory), "folder", existing)
        self.assertEqual(result["status"], "existing_verified")
        self.assertEqual(result["target_token"], "today-sheet")
        migrate.assert_called_once()
        self.assertEqual(migrate.call_args.args[0], "today-sheet")
        verify.assert_called_once()
        self.assertEqual(verify.call_args.args[0], "today-sheet")
        cli.copy_sheet.assert_not_called()
        cli.delete_file.assert_not_called()
        # Non-sheet items are preserved untouched.
        self.assertIn(
            {"token": "upload", "type": "file"},
            existing["AR007F27尺寸表20261205"],
        )

    def test_folder_with_same_name_is_never_verified_as_workbook(self) -> None:
        cli = Mock()
        cli.copy_sheet.return_value = {"token": "new-copy", "type": "sheet"}
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        existing = {"AR007F27尺寸表20261205": [{"token": "folder-token", "type": "folder"}]}
        with tempfile.TemporaryDirectory() as directory:
            with (
                patch.object(writer, "_verify", return_value={"ok": True}),
                patch.object(writer, "_trim_new_copy"),
            ):
                result = writer._write_one(self._item(), Path(directory), "folder", existing)
        self.assertEqual(result["status"], "created")
        self.assertEqual(result["target_token"], "new-copy")
        cli.copy_sheet.assert_called_once_with("source", "folder", "AR007F27尺寸表20261205")
        workbook_tokens = [call.args[0] for call in cli.workbook_info.call_args_list]
        self.assertNotIn("folder-token", workbook_tokens)
        cli.delete_file.assert_not_called()
        self.assertIn(
            {"token": "folder-token", "type": "folder"},
            existing["AR007F27尺寸表20261205"],
        )

    def test_duplicate_sheets_with_planned_name_still_conflict(self) -> None:
        cli = Mock()
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        existing = {
            "AR007F27尺寸表20261205": [
                {"token": "sheet-a", "type": "sheet"},
                {"token": "sheet-b", "type": "sheet"},
            ]
        }
        with tempfile.TemporaryDirectory() as directory:
            with self.assertRaises(TestWriteError) as caught:
                writer._write_one(self._item(), Path(directory), "folder", existing)
        self.assertIn("Multiple target files already exist", str(caught.exception))
        cli.copy_sheet.assert_not_called()
        cli.delete_file.assert_not_called()
        cli.workbook_info.assert_not_called()


class MixedTabWorkbookTests(unittest.TestCase):
    """AR007F27-style workbooks: primary dimensions tab plus exact 尺码表 companion."""

    def test_trim_keeps_primary_and_companion_and_deletes_other_tabs(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = _mixed_workbook()
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        with patch.object(writer, "_verify", return_value={}):
            writer._trim_new_copy("copy", _extracted_payload())
        cli.preflight.assert_called_once_with("copy", "size", 40, "P")
        # Only the primary tab is cropped at 裁床要求; the companion stays whole.
        cli.delete_rows.assert_called_once_with("copy", "size", "12:40")
        deleted = sorted(call.args[1] for call in cli.delete_sheet.call_args_list)
        self.assertEqual(deleted, ["bom", "order"])

    def test_trim_validates_companion_tab_before_any_destructive_call(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = _mixed_workbook(with_companion=False)
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        with self.assertRaises(TestWriteError):
            writer._trim_new_copy("copy", _extracted_payload())
        cli.unhide_sheet.assert_not_called()
        cli.preflight.assert_not_called()
        cli.delete_rows.assert_not_called()
        cli.delete_sheet.assert_not_called()

    def test_trim_rejects_companion_copy_missing_scanned_rows(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = _mixed_workbook(
            sheets=[
                {"sheet_id": "order", "title": "下单表", "row_count": 10},
                {"sheet_id": "size", "title": "2026-11-24退改更新尺寸表", "row_count": 40},
                {"sheet_id": "chart", "title": "尺码表", "row_count": 1, "column_count": 8},
                {"sheet_id": "bom", "title": "大货BOM", "row_count": 50},
            ]
        )
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        with self.assertRaises(TestWriteError):
            writer._trim_new_copy("copy", _extracted_payload())
        cli.delete_sheet.assert_not_called()
        cli.delete_rows.assert_not_called()

    def test_trim_keeps_blank_companion_tab_without_row_floor_check(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = _mixed_workbook()
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload(companion={"copy_range": "", "rows": []})
        with patch.object(writer, "_verify", return_value={}):
            writer._trim_new_copy("copy", payload)
        cli.delete_rows.assert_called_once_with("copy", "size", "12:40")
        deleted = sorted(call.args[1] for call in cli.delete_sheet.call_args_list)
        self.assertEqual(deleted, ["bom", "order"])

    def test_verify_accepts_two_retained_tabs_and_reports_companion(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 2,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 2,
                    "column_count": 4,
                    "float_image_count": 1,
                },
            ],
        }
        primary_rows = [["款号", "AR007F27"] + [""] * 14, [""] * 16]
        primary_rows.extend([[""] * 16 for _ in range(9)])
        companion_rows = [["尺码", "S", "M", "L"], ["胸围", "90", "94", "98"]]
        remote_by_sheet = {
            "size": primary_rows,
            "chart": companion_rows,
        }
        cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
            "annotated_csv": _annotated_csv(remote_by_sheet[sheet_id])
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload(companion={"image_count": 1})
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(Path(directory), primary_rows, companion_rows)
            result = writer._verify("target", "source", payload, Path(directory))
        self.assertEqual(result["companion_sheet_name"], "尺码表")
        self.assertEqual(result["companion_verified_range"], "A1:D2")
        self.assertEqual(result["companion_verified_rows"], 2)
        self.assertEqual(result["companion_image_count"], 1)
        self.assertEqual(result["companion_merged_cells_count"], 0)

    def test_verify_flags_missing_companion_as_worksheet_structure_mismatch(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = _mixed_workbook(with_companion=False)
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        with tempfile.TemporaryDirectory() as directory:
            with self.assertRaises(TargetContentMismatch) as caught:
                writer._verify("target", "source", _extracted_payload(), Path(directory))
        self.assertIn("worksheets", str(caught.exception))

    def test_verify_flags_duplicate_titles_as_worksheet_structure_mismatch(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = _mixed_workbook(
            sheets=[
                {"sheet_id": "size", "title": "2026-11-24退改更新尺寸表", "row_count": 11},
                {"sheet_id": "chart", "title": "尺码表", "row_count": 2},
                {"sheet_id": "chart-copy", "title": "尺码表 ", "row_count": 2},
            ]
        )
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        with tempfile.TemporaryDirectory() as directory:
            with self.assertRaises(TargetContentMismatch) as caught:
                writer._verify("target", "source", _extracted_payload(), Path(directory))
        self.assertIn("worksheets", str(caught.exception))

    def test_verify_fails_when_companion_content_differs(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 2,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 2,
                    "column_count": 4,
                    "float_image_count": 0,
                },
            ],
        }
        primary_rows = [["款号", "AR007F27"] + [""] * 14, [""] * 16]
        primary_rows.extend([[""] * 16 for _ in range(9)])
        local_companion_rows = [["尺码", "S", "M", "L"], ["胸围", "90", "94", "98"]]
        remote_by_sheet = {
            "size": primary_rows,
            "chart": [["尺码", "S", "M", "L"], ["胸围", "92", "94", "98"]],
        }
        cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
            "annotated_csv": _annotated_csv(remote_by_sheet[sheet_id])
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(Path(directory), primary_rows, local_companion_rows)
            with self.assertRaises(TargetContentMismatch) as caught:
                writer._verify(
                    "target",
                    "source",
                    _extracted_payload(),
                    Path(directory),
                )
        self.assertIn("尺码表", str(caught.exception))
        self.assertIn("row 2 column 2: '90' != '92'", str(caught.exception))

    def test_verify_fails_when_target_companion_keeps_deleted_row_or_column(self) -> None:
        """The target companion is verified over its whole grid, not just the
        scanned compact range: a source edit that removed the last row/column
        leaves stale values outside the scanned range in older copies, which
        must fail verification instead of returning unchanged."""
        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 2,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 2,
                    "column_count": 4,
                    "float_image_count": 0,
                },
            ],
        }
        primary_rows = [["款号", "AR007F27"] + [""] * 14, [""] * 16]
        primary_rows.extend([[""] * 16 for _ in range(9)])
        remote_by_sheet = {
            "size": primary_rows,
            # The copy predates a source edit that deleted the 胸围 row and the
            # L column; those values sit outside the new compact A1:C1 range.
            "chart": [["尺码", "S", "M", "L"], ["胸围", "90", "94", "98"]],
        }
        # The fake honors the requested range like the real csv-get, so a
        # range-limited read would silently match and let the stale grid pass.
        cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
            "annotated_csv": _annotated_csv_slice(remote_by_sheet[sheet_id], a1_range)
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload(
            companion={"copy_range": "A1:C1", "rows": [["尺码", "S", "M"]]}
        )
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(Path(directory), primary_rows, payload["companion"]["rows"])
            with self.assertRaises(TargetContentMismatch) as caught:
                writer._verify("target", "source", payload, Path(directory))
        message = str(caught.exception)
        self.assertIn("compact range", message)
        self.assertIn("A1:D2", message)
        self.assertIn("A1:C1", message)

    def test_verify_reads_target_companion_grid_beyond_first_chunk(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 2,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 95,
                    "column_count": 4,
                    "float_image_count": 0,
                },
            ],
        }
        primary_rows = [["款号", "AR007F27"] + [""] * 14, [""] * 16]
        primary_rows.extend([[""] * 16 for _ in range(9)])
        target_chart = [[""] * 4 for _ in range(95)]
        target_chart[0] = ["尺码", "S", "M", "L"]
        target_chart[1] = ["胸围", "90", "94", "98"]
        target_chart[94][3] = "XXL"
        remote_by_sheet = {"size": primary_rows, "chart": target_chart}
        cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
            "annotated_csv": _annotated_csv_slice(remote_by_sheet[sheet_id], a1_range)
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload()
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(Path(directory), primary_rows, payload["companion"]["rows"])
            with self.assertRaises(TargetContentMismatch) as caught:
                writer._verify("target", "source", payload, Path(directory))
        self.assertIn("A1:D95", str(caught.exception))
        chart_ranges = [
            call.args[2] for call in cli.csv_get.call_args_list if call.args[1] == "chart"
        ]
        self.assertEqual(chart_ranges, ["A1:D80", "A81:D95"])

    def test_verify_accepts_companion_blank_rows_outside_scanned_range(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 2,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 100,
                    "column_count": 8,
                    "float_image_count": 0,
                },
            ],
        }
        primary_rows = [["款号", "AR007F27"] + [""] * 14, [""] * 16]
        primary_rows.extend([[""] * 16 for _ in range(9)])
        target_chart = [[""] * 8 for _ in range(100)]
        target_chart[0] = ["尺码", "S", "M", "L", "", "", "", ""]
        target_chart[1] = ["胸围", "90", "94", "98", "", "", "", ""]
        remote_by_sheet = {"size": primary_rows, "chart": target_chart}
        cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
            "annotated_csv": _annotated_csv_slice(remote_by_sheet[sheet_id], a1_range)
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(Path(directory), primary_rows, [["尺码", "S", "M", "L"], ["胸围", "90", "94", "98"]])
            result = writer._verify("target", "source", _extracted_payload(), Path(directory))
        chart_ranges = [
            call.args[2] for call in cli.csv_get.call_args_list if call.args[1] == "chart"
        ]
        self.assertEqual(chart_ranges, ["A1:H80", "A81:H100"])
        self.assertEqual(result["companion_verified_range"], "A1:D2")
        self.assertEqual(result["companion_verified_rows"], 2)

    def test_verify_matches_blank_companion_and_reports_zero_rows(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 2,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 30,
                    "column_count": 8,
                    "float_image_count": 0,
                },
            ],
        }
        primary_rows = [["款号", "AR007F27"] + [""] * 14, [""] * 16]
        primary_rows.extend([[""] * 16 for _ in range(9)])
        remote_by_sheet = {
            "size": primary_rows,
            "chart": [[""] * 8 for _ in range(30)],
        }
        cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
            "annotated_csv": _annotated_csv_slice(remote_by_sheet[sheet_id], a1_range)
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload(companion={"copy_range": "", "rows": []})
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(Path(directory), primary_rows, companion_rows=[])
            result = writer._verify("target", "source", payload, Path(directory))
        self.assertEqual(result["companion_verified_range"], "")
        self.assertEqual(result["companion_verified_rows"], 0)

    def test_verify_fails_when_blank_companion_gained_content(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 2,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 30,
                    "column_count": 8,
                    "float_image_count": 0,
                },
            ],
        }
        primary_rows = [["款号", "AR007F27"] + [""] * 14, [""] * 16]
        primary_rows.extend([[""] * 16 for _ in range(9)])
        target_chart = [[""] * 8 for _ in range(30)]
        target_chart[4][2] = "遗留"
        remote_by_sheet = {"size": primary_rows, "chart": target_chart}
        cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
            "annotated_csv": _annotated_csv_slice(remote_by_sheet[sheet_id], a1_range)
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload(companion={"copy_range": "", "rows": []})
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(Path(directory), primary_rows, companion_rows=[])
            with self.assertRaises(TargetContentMismatch) as caught:
                writer._verify("target", "source", payload, Path(directory))
        self.assertIn("(blank)", str(caught.exception))
        self.assertIn("A1:C5", str(caught.exception))

    def test_verify_target_companion_incomplete_metadata_is_operational_error(self) -> None:
        """Incomplete target-side companion metadata is an operational problem,
        not a content mismatch: it must not be reported as
        TargetContentMismatch, which would trigger update or prune."""
        primary_rows = [["款号", "AR007F27"], [""] * 15]
        primary_rows.extend([[""] * 16 for _ in range(9)])

        def verify_with(broken_companion: dict) -> Exception:
            cli = Mock()
            cli.workbook_info.return_value = {
                "revision": "9",
                "sheets": [
                    {
                        "sheet_id": "size",
                        "title": "2026-11-24退改更新尺寸表",
                        "row_count": 11,
                        "column_count": 16,
                        "float_image_count": 0,
                    },
                    {
                        "sheet_id": "chart",
                        "title": "尺码表",
                        "row_count": 2,
                        "column_count": 4,
                        **broken_companion,
                    },
                ],
            }
            cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
                "has_more": False,
                "annotated_csv": _annotated_csv(primary_rows)
                if sheet_id == "size"
                else _annotated_csv([[""] * 4]),
            }
            writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
            with tempfile.TemporaryDirectory() as directory:
                _write_item_csv(Path(directory), primary_rows, [["尺码", "S"]])
                try:
                    writer._verify("target", "source", _extracted_payload(), Path(directory))
                except Exception as exc:
                    return exc
            raise AssertionError("expected _verify to fail")

        for broken, expected_message in (
            ({"sheet_id": "", "row_count": 2}, "has no sheet id"),
            ({"row_count": 0}, "incomplete grid metadata"),
            ({"column_count": 0}, "incomplete grid metadata"),
        ):
            exc = verify_with(broken)
            self.assertIsInstance(exc, TestWriteError)
            self.assertNotIsInstance(exc, TargetContentMismatch)
            self.assertIn(expected_message, str(exc))

    def test_verify_target_companion_missing_csv_payload_is_operational_error(self) -> None:
        """A malformed read response (no annotated_csv string) on the target
        companion raises an operational error, not a content mismatch."""
        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 2,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 2,
                    "column_count": 4,
                    "float_image_count": 0,
                },
            ],
        }
        primary_rows = [["款号", "AR007F27"], [""]]

        def fake_csv_get(token: str, sheet_id: str, a1_range: str) -> dict:
            if sheet_id == "size":
                return {"has_more": False, "annotated_csv": _annotated_csv(primary_rows)}
            return {"has_more": False}

        cli.csv_get.side_effect = fake_csv_get
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(Path(directory), primary_rows, [["尺码", "S", "M", "L"], ["胸围", "90", "94", "98"]])
            with self.assertRaises(Exception) as caught:
                writer._verify("target", "source", _extracted_payload(), Path(directory))
        self.assertNotIsInstance(caught.exception, TargetContentMismatch)
        self.assertIn("annotated_csv", str(caught.exception))

    def test_verify_target_companion_nonempty_malformed_payload_is_operational_error(
        self,
    ) -> None:
        """A non-empty payload without row records is an operational failure,
        never a blank companion: treating it as content would make the writer
        update or prune a target based on a degraded read."""
        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 2,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 2,
                    "column_count": 4,
                    "float_image_count": 0,
                },
            ],
        }
        primary_rows = [["款号", "AR007F27"], [""]]

        def fake_csv_get(token: str, sheet_id: str, a1_range: str) -> dict:
            if sheet_id == "size":
                return {"has_more": False, "annotated_csv": _annotated_csv(primary_rows)}
            return {"has_more": False, "annotated_csv": "error: invalid range"}

        cli.csv_get.side_effect = fake_csv_get
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(
                Path(directory),
                primary_rows,
                [["尺码", "S", "M", "L"], ["胸围", "90", "94", "98"]],
            )
            with self.assertRaises(Exception) as caught:
                writer._verify("target", "source", _extracted_payload(), Path(directory))
        self.assertNotIsInstance(caught.exception, TargetContentMismatch)
        self.assertIn("without any parsable row records", str(caught.exception))

    def test_verify_fails_when_companion_metadata_counts_differ(self) -> None:
        primary_rows = [["款号", "AR007F27"] + [""] * 14, [""] * 16]
        primary_rows.extend([[""] * 16 for _ in range(9)])
        companion_rows = [["尺码", "S", "M", "L"], ["胸围", "90", "94", "98"]]

        def verify_with(target_images: int, target_merged: int, payload: dict) -> Exception | None:
            cli = Mock()
            cli.workbook_info.return_value = {
                "revision": "9",
                "sheets": [
                    {
                        "sheet_id": "size",
                        "title": "2026-11-24退改更新尺寸表",
                        "row_count": 11,
                        "column_count": 2,
                        "float_image_count": 0,
                    },
                    {
                        "sheet_id": "chart",
                        "title": "尺码表",
                        "row_count": 2,
                        "column_count": 4,
                        "float_image_count": target_images,
                        "merged_cells_count": target_merged,
                    },
                ],
            }
            remote_by_sheet = {"size": primary_rows, "chart": companion_rows}
            cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
                "annotated_csv": _annotated_csv(remote_by_sheet[sheet_id])
            }
            writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
            with tempfile.TemporaryDirectory() as directory:
                _write_item_csv(Path(directory), primary_rows, companion_rows)
                try:
                    writer._verify("target", "source", payload, Path(directory))
                except TargetContentMismatch as exc:
                    return exc
            return None

        lost_images = verify_with(
            target_images=0,
            target_merged=0,
            payload=_extracted_payload(companion={"image_count": 2}),
        )
        assert lost_images is not None
        self.assertIn("image count 0 != scanned 2", str(lost_images))
        lost_merges = verify_with(
            target_images=2,
            target_merged=0,
            payload=_extracted_payload(companion={"image_count": 2, "merged_cells_count": 3}),
        )
        assert lost_merges is not None
        self.assertIn("merged cell count 0 != scanned 3", str(lost_merges))

    def test_companion_only_edit_creates_updated_copy_and_prunes_old_version(self) -> None:
        cli = Mock()
        cli.copy_sheet.return_value = {
            "token": "new-copy",
            "url": "https://example.feishu.cn/sheets/new-copy",
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        item = {
            "source": {"token": "source", "item_type": "sheet"},
            "extracted": _extracted_payload(),
            "planned_test_filename": "AR007F27尺寸表20261205",
        }
        with tempfile.TemporaryDirectory() as directory:
            with (
                patch.object(
                    writer,
                    "_verify",
                    side_effect=[
                        TargetContentMismatch("companion sheet does not match preview CSV"),
                        {"verified_range": "A1:P11"},
                    ],
                ),
                patch.object(writer, "_trim_new_copy"),
            ):
                result = writer._write_one(
                    item,
                    Path(directory),
                    "folder",
                    {"AR007F27尺寸表20261128": [{"token": "old-single-tab", "type": "sheet"}]},
                )
        self.assertEqual(result["status"], "updated")
        cli.copy_sheet.assert_called_once_with("source", "folder", "AR007F27尺寸表20261205")
        self.assertEqual(
            [row["token"] for row in result["removed_old_versions"]],
            ["old-single-tab"],
        )
        cli.delete_file.assert_called_once_with("old-single-tab", "sheet")

    def test_old_single_tab_target_recovers_via_new_dated_version(self) -> None:
        """A historical single-tab target fails companion structure verification
        and is replaced by a verified new dated version."""
        cli = Mock()
        cli.copy_sheet.return_value = {
            "token": "new-copy",
            "url": "https://example.feishu.cn/sheets/new-copy",
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        item = {
            "source": {"token": "source", "item_type": "sheet"},
            "extracted": _extracted_payload(),
            "planned_test_filename": "AR007F27尺寸表20261205",
        }
        with tempfile.TemporaryDirectory() as directory:
            with (
                patch.object(
                    writer,
                    "_verify",
                    side_effect=[
                        TargetContentMismatch(
                            "Target old has 1 worksheets instead of expected 2"
                        ),
                        {"verified_range": "A1:P11"},
                    ],
                ),
                patch.object(writer, "_trim_new_copy"),
            ):
                result = writer._write_one(
                    item,
                    Path(directory),
                    "folder",
                    {"AR007F27尺寸表20261128": [{"token": "old", "type": "sheet"}]},
                )
        self.assertEqual(result["status"], "updated")

    def test_same_day_target_missing_companion_fails_without_new_copy(self) -> None:
        """A same-day target that cannot be resolved for the planned tab set
        is a structural/rename failure: the style fails and no copy is made."""
        cli = Mock()
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        item = {
            "source": {"token": "source", "item_type": "sheet"},
            "extracted": _extracted_payload(),
            "planned_test_filename": "AR007F27尺寸表20261205",
        }
        with tempfile.TemporaryDirectory() as directory:
            with patch.object(
                writer,
                "_migrate_target_sheet_names",
                side_effect=TargetContentMismatch(
                    "Target today has 1 worksheets instead of expected 2"
                ),
            ):
                with self.assertRaises(TestWriteError) as caught:
                    writer._write_one(
                        item,
                        Path(directory),
                        "folder",
                        {"AR007F27尺寸表20261205": [{"token": "today", "type": "sheet"}]},
                    )
        self.assertIn("1 worksheets", str(caught.exception))
        self.assertIn("Renaming existing target", str(caught.exception))
        cli.copy_sheet.assert_not_called()
        cli.delete_file.assert_not_called()

    def test_subsequent_unchanged_run_keeps_verified_two_tab_target(self) -> None:
        cli = Mock()
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        item = {
            "source": {"token": "source", "item_type": "sheet"},
            "extracted": _extracted_payload(),
            "planned_test_filename": "AR007F27尺寸表20261205",
        }
        verification = {"verified_range": "A1:P11", "companion_verified_range": "A1:D2"}
        with tempfile.TemporaryDirectory() as directory:
            with patch.object(writer, "_verify", return_value=verification):
                result = writer._write_one(
                    item,
                    Path(directory),
                    "folder",
                    {"AR007F27尺寸表20261204": [{"token": "two-tab-target", "type": "sheet"}]},
                )
        self.assertEqual(result["status"], "unchanged_verified")
        self.assertEqual(result["target_token"], "two-tab-target")
        self.assertEqual(result["companion_verified_range"], "A1:D2")
        self.assertEqual(result["removed_old_versions"], [])
        cli.copy_sheet.assert_not_called()
        cli.delete_file.assert_not_called()

    def test_legacy_report_without_companion_keeps_single_tab_verification(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "3",
            "sheets": [{"sheet_id": "only", "title": "尺寸表", "row_count": 11, "float_image_count": 0}],
        }
        primary_rows = [["款号", "YP639"], ["", ""]]
        primary_rows.extend([[""] * 2 for _ in range(9)])
        cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
            "annotated_csv": _annotated_csv(primary_rows)
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(Path(directory), primary_rows, style_no="YP639")
            legacy_extracted = _extracted_payload(with_companion=False)
            legacy_extracted["style_no"] = "YP639"
            # The single retained tab must carry the alias the report scanned.
            legacy_extracted["alias"] = "尺寸表"
            result = writer._verify("target", "source", legacy_extracted, Path(directory))
        self.assertNotIn("companion_sheet_name", result)
        self.assertEqual(result["verified_range"], "A1:P11")
        self.assertEqual(result["verified_rows"], 11)


def _extra_sheets_payload() -> list[dict]:
    return [
        {
            "title": "尺寸&工艺",
            "copy_range": "A1:B6",
            "boundary_row": 7,
            "merged_cells_count": 0,
            "image_count": 0,
        }
    ]


def _extra_workbook(*, with_extra: bool = True, extra_row_count: int = 20) -> dict:
    """AR0024S27-style workbook: primary + pre-revision 尺寸&工艺 extra + companion."""
    sheets = [
        {"sheet_id": "order", "title": "下单表", "row_count": 10},
        {"sheet_id": "size", "title": "2026-11-24退改更新尺寸表", "row_count": 40},
        {"sheet_id": "old-size", "title": "尺寸&工艺", "row_count": extra_row_count, "column_count": 10},
        {"sheet_id": "chart", "title": "尺码表", "row_count": 30, "column_count": 8},
        {"sheet_id": "bom", "title": "大货BOM", "row_count": 50},
    ]
    if not with_extra:
        sheets = [sheet for sheet in sheets if sheet["sheet_id"] != "old-size"]
    return {"revision": "41", "sheets": sheets}


class CroppedCompanionWriterTests(unittest.TestCase):
    """Fresh scans carry boundary_row on the exact 尺码表 companion, so the
    companion is trimmed/verified like any other cropped size tab."""

    def test_trim_crops_companion_at_its_boundary_and_deletes_other_tabs(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = _mixed_workbook()
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload(companion={"boundary_row": 3})
        with patch.object(writer, "_verify", return_value={}):
            writer._trim_new_copy("copy", payload)
        trim_calls = [call.args for call in cli.delete_rows.call_args_list]
        self.assertIn(("copy", "size", "12:40"), trim_calls)
        self.assertIn(("copy", "chart", "3:30"), trim_calls)
        self.assertEqual(len(trim_calls), 2)
        deleted = sorted(call.args[1] for call in cli.delete_sheet.call_args_list)
        self.assertEqual(deleted, ["bom", "order"])

    def test_trim_rejects_companion_scanned_range_reaching_boundary(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = _mixed_workbook()
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload(
            companion={
                "boundary_row": 3,
                "copy_range": "A1:D3",
                "rows": [["尺码", "S"], ["胸围", "90"], ["裁床要求", ""]],
            }
        )
        with self.assertRaises(TestWriteError) as caught:
            writer._trim_new_copy("copy", payload)
        self.assertIn("boundary row", str(caught.exception))
        cli.delete_rows.assert_not_called()
        cli.delete_sheet.assert_not_called()

    def test_trim_rejects_invalid_companion_boundary_row(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = _mixed_workbook()
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload(companion={"boundary_row": 0})
        with self.assertRaises(TestWriteError) as caught:
            writer._trim_new_copy("copy", payload)
        self.assertIn("invalid boundary row", str(caught.exception))
        cli.delete_rows.assert_not_called()
        cli.delete_sheet.assert_not_called()

    def test_verify_accepts_cropped_companion_without_whole_tab_count_assertions(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 16,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 2,
                    "column_count": 4,
                    "float_image_count": 5,
                    "merged_cells_count": 4,
                },
            ],
        }
        primary_rows = [["款号", "AR007F27"] + [""] * 14]
        primary_rows.extend([[""] * 16 for _ in range(10)])
        companion_rows = [["尺码", "S", "M", "L"], ["胸围", "90", "94", "98"]]
        remote_by_sheet = {"size": primary_rows, "chart": companion_rows}
        cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
            "annotated_csv": _annotated_csv_slice(remote_by_sheet[sheet_id], a1_range)
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload(
            companion={
                "boundary_row": 3,
                "image_count": 7,
                "merged_cells_count": 9,
            }
        )
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(Path(directory), primary_rows, companion_rows)
            result = writer._verify("target", "source", payload, Path(directory))
        self.assertEqual(result["companion_verified_range"], "A1:D2")
        self.assertEqual(result["companion_boundary_row"], 3)
        self.assertEqual(result["companion_image_count"], 5)
        self.assertEqual(result["companion_merged_cells_count"], 4)

    def test_verify_rejects_stale_uncropped_companion_target(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 16,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 30,
                    "column_count": 4,
                    "float_image_count": 0,
                },
            ],
        }
        primary_rows = [["款号", "AR007F27"] + [""] * 14]
        primary_rows.extend([[""] * 16 for _ in range(10)])
        full_companion_grid = [[""] * 4 for _ in range(30)]
        full_companion_grid[0] = ["尺码", "S", "M", "L"]
        full_companion_grid[1] = ["胸围", "90", "94", "98"]
        full_companion_grid[2][0] = "裁床要求"
        full_companion_grid[3][0] = "车间要求"
        companion_rows = full_companion_grid[:2]
        remote_by_sheet = {"size": primary_rows, "chart": full_companion_grid}
        cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
            "annotated_csv": _annotated_csv_slice(remote_by_sheet[sheet_id], a1_range)
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload(companion={"boundary_row": 3})
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(Path(directory), primary_rows, companion_rows)
            with self.assertRaises(TargetContentMismatch) as caught:
                writer._verify("target", "source", payload, Path(directory))
        message = str(caught.exception)
        self.assertIn("尺码表", message)
        self.assertIn("compact range", message)
        self.assertIn("A1:D4", message)

    def test_verify_rejects_boundary_label_left_in_cropped_companion(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 16,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 2,
                    "column_count": 2,
                    "float_image_count": 0,
                },
            ],
        }
        primary_rows = [["款号", "AR007F27"] + [""] * 14]
        primary_rows.extend([[""] * 16 for _ in range(10)])
        companion_rows = [["尺码", "S"], ["裁床要求", ""]]
        remote_by_sheet = {"size": primary_rows, "chart": companion_rows}
        cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
            "annotated_csv": _annotated_csv_slice(remote_by_sheet[sheet_id], a1_range)
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload(
            companion={
                "boundary_row": 3,
                "copy_range": "A1:B2",
                "rows": companion_rows,
            }
        )
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(Path(directory), primary_rows, companion_rows)
            with self.assertRaises(TargetContentMismatch) as caught:
                writer._verify("target", "source", payload, Path(directory))
        self.assertIn("Boundary label remains", str(caught.exception))


class Yss002ImportedImageRegressionTests(unittest.TestCase):
    """YSS002 regression: a WPS =DISPIMG formula in the source xlsx comes back
    as either blank or #NAME? after Feishu import. All imported-image paths
    (primary, cropped companion, extra size sheet) accept both spellings and
    count the converted cell."""

    def test_verify_accepts_name_error_dispimg_in_primary_companion_and_extra(self) -> None:
        primary_rows = [["款号", "YSS002"] + [""] * 14]
        for _ in range(9):
            primary_rows.append([""] * 16)
        primary_rows[1][1] = '=DISPIMG("ID_PRIMARY",1)'

        companion_rows = [[""] * 4 for _ in range(34)]
        companion_rows[0] = ["尺码", "S", "M", "L"]
        companion_rows[33] = ["图片", "", '=DISPIMG("ID_COMPANION",1)', ""]

        extra_rows = [[""] * 2 for _ in range(6)]
        extra_rows[0] = ["工序", "图片"]
        extra_rows[5] = ["车线", '=DISPIMG("ID_EXTRA",1)']

        remote_primary = [list(row) for row in primary_rows]
        remote_primary[1][1] = "#NAME?"
        remote_companion = [list(row) for row in companion_rows]
        remote_companion[33][2] = "#NAME?"
        remote_extra = [list(row) for row in extra_rows]
        remote_extra[5][1] = "#NAME?"

        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 16,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "old-size",
                    "title": "尺寸&工艺",
                    "row_count": 6,
                    "column_count": 2,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 34,
                    "column_count": 4,
                    "float_image_count": 0,
                },
            ],
        }
        remote_by_sheet = {
            "size": remote_primary,
            "old-size": remote_extra,
            "chart": remote_companion,
        }
        cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
            "annotated_csv": _annotated_csv_slice(remote_by_sheet[sheet_id], a1_range)
        }
        payload = _extracted_payload(
            companion={
                "title": "尺码表",
                "copy_range": "A1:D34",
                "boundary_row": 40,
                "rows": companion_rows,
            },
            extra_sheets=[
                {
                    "title": "尺寸&工艺",
                    "copy_range": "A1:B6",
                    "boundary_row": 7,
                    "merged_cells_count": 0,
                    "image_count": 0,
                }
            ],
        )
        payload["style_no"] = "YSS002"
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(
                Path(directory),
                primary_rows,
                companion_rows,
                style_no="YSS002",
                extra_rows=[extra_rows],
            )
            result = writer._verify(
                "target",
                "source",
                payload,
                Path(directory),
                allow_imported_images=True,
            )
        self.assertEqual(result["converted_image_cells"], 3)
        self.assertEqual(result["companion_converted_image_cells"], 1)
        self.assertEqual(result["companion_verified_range"], "A1:D34")
        self.assertEqual(result["companion_boundary_row"], 40)
        self.assertEqual(result["extra_sheets"][0]["converted_image_cells"], 1)

    def test_verify_accepts_trailing_dispimg_becoming_blank_in_companion_and_extra(self) -> None:
        """When a trailing DISPIMG cell on a cropped companion/extra tab is
        imported as blank, its remote compact range shrinks; comparison and
        range checks accept the shrink and count the converted cells."""
        primary_rows = [["款号", "YSS002"] + [""] * 14]
        primary_rows.extend([[""] * 16 for _ in range(10)])
        companion_rows = [
            ["尺码", "S", "M", '=DISPIMG("ID_COMP_RIGHT",1)'],
            ["胸围", "90", "94", ""],
            ["腰围", "70", "", '=DISPIMG("ID_COMP_LAST",1)'],
        ]
        extra_rows = [
            ["工序", "图片"],
            ["", '=DISPIMG("ID_EXTRA_ROW",1)'],
        ]
        remote_companion = [
            ["尺码", "S", "M", ""],
            ["胸围", "90", "94", ""],
            ["腰围", "70", "", ""],
        ]
        remote_extra = [
            ["工序", "图片"],
            ["", ""],
        ]
        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 16,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 3,
                    "column_count": 4,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "old-size",
                    "title": "尺寸&工艺",
                    "row_count": 2,
                    "column_count": 2,
                    "float_image_count": 0,
                },
            ],
        }
        remote_by_sheet = {
            "size": primary_rows,
            "chart": remote_companion,
            "old-size": remote_extra,
        }
        cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
            "annotated_csv": _annotated_csv_slice(remote_by_sheet[sheet_id], a1_range)
        }
        payload = _extracted_payload(
            companion={
                "title": "尺码表",
                "copy_range": "A1:D3",
                "boundary_row": 4,
                "rows": companion_rows,
            },
            extra_sheets=[
                {
                    "title": "尺寸&工艺",
                    "copy_range": "A1:B2",
                    "boundary_row": 3,
                    "merged_cells_count": 0,
                    "image_count": 0,
                }
            ],
        )
        payload["style_no"] = "YSS002"
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(
                Path(directory),
                primary_rows,
                companion_rows,
                style_no="YSS002",
                extra_rows=[extra_rows],
            )
            result = writer._verify(
                "target",
                "source",
                payload,
                Path(directory),
                allow_imported_images=True,
            )
        self.assertEqual(result["companion_verified_range"], "A1:C3")
        self.assertEqual(result["companion_converted_image_cells"], 2)
        self.assertEqual(result["extra_sheets"][0]["verified_range"], "A1:B1")
        self.assertEqual(result["extra_sheets"][0]["converted_image_cells"], 1)
        self.assertEqual(result["converted_image_cells"], 3)

    def test_imported_image_verification_rejects_target_content_beyond_scanned_range(
        self,
    ) -> None:
        """A target tab that kept an extra nonempty row beyond the compact
        scanned range must still fail even in imported-image tolerance mode."""
        primary_rows = [["款号", "YSS002"] + [""] * 14]
        primary_rows.extend([[""] * 16 for _ in range(10)])
        companion_rows = [["尺码", "S", "M"], ["胸围", "90", "94"]]
        remote_companion = [
            ["尺码", "S", "M"],
            ["胸围", "90", "94"],
            ["旧内容", "", ""],
        ]
        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 16,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 3,
                    "column_count": 3,
                    "float_image_count": 0,
                },
            ],
        }
        remote_by_sheet = {"size": primary_rows, "chart": remote_companion}
        cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
            "annotated_csv": _annotated_csv_slice(remote_by_sheet[sheet_id], a1_range)
        }
        payload = _extracted_payload(
            companion={
                "title": "尺码表",
                "copy_range": "A1:C2",
                "boundary_row": 3,
                "rows": companion_rows,
            }
        )
        payload["style_no"] = "YSS002"
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(
                Path(directory),
                primary_rows,
                companion_rows,
                style_no="YSS002",
            )
            with self.assertRaises(TargetContentMismatch):
                writer._verify(
                    "target",
                    "source",
                    payload,
                    Path(directory),
                    allow_imported_images=True,
                )

    def test_imported_image_verification_still_rejects_real_value_differences(self) -> None:
        payload = _extracted_payload()
        primary_rows = [["款号", "YSS002"] + [""] * 14]
        primary_rows.extend([[""] * 16 for _ in range(9)])
        remote_rows = [list(row) for row in primary_rows]
        remote_rows[0][1] = "YSS003"

        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 10,
                    "column_count": 16,
                    "float_image_count": 0,
                }
            ],
        }
        cli.csv_get.return_value = {
            "annotated_csv": _annotated_csv_slice(remote_rows, "A1:P10")
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(Path(directory), primary_rows, style_no="YSS002")
            with self.assertRaises(TargetContentMismatch):
                writer._verify(
                    "target",
                    "source",
                    payload,
                    Path(directory),
                    allow_imported_images=True,
                )


class ExtraSizeSheetWriterTests(unittest.TestCase):
    """AR0024S27-style workbooks: primary + pre-revision 尺寸&工艺 page cropped
    at its own 裁床要求 boundary next to the exact 尺码表 companion."""

    def test_trim_keeps_primary_companion_and_extra_and_deletes_other_tabs(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = _extra_workbook()
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload(extra_sheets=_extra_sheets_payload())
        with patch.object(writer, "_verify", return_value={}):
            writer._trim_new_copy("copy", payload)
        cli.preflight.assert_called_once_with("copy", "size", 40, "P")
        # Both the primary tab and the extra size tab are cropped at their own
        # 裁床要求 boundary; the companion stays whole.
        trim_calls = [call.args for call in cli.delete_rows.call_args_list]
        self.assertIn(("copy", "size", "12:40"), trim_calls)
        self.assertIn(("copy", "old-size", "7:20"), trim_calls)
        self.assertEqual(len(trim_calls), 2)
        deleted = sorted(call.args[1] for call in cli.delete_sheet.call_args_list)
        self.assertEqual(deleted, ["bom", "order"])

    def test_trim_keeps_legacy_extra_without_boundary_row_whole(self) -> None:
        """A report produced by the earlier full-page extra implementation has
        no boundary_row; it must not be cropped by guesswork."""
        cli = Mock()
        cli.workbook_info.return_value = _extra_workbook()
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        legacy_extra = [
            {
                "title": "尺寸&工艺",
                "copy_range": "A1:B11",
                "merged_cells_count": 0,
                "image_count": 0,
            }
        ]
        with patch.object(writer, "_verify", return_value={}):
            writer._trim_new_copy("copy", _extracted_payload(extra_sheets=legacy_extra))
        self.assertEqual(
            [call.args for call in cli.delete_rows.call_args_list],
            [("copy", "size", "12:40")],
        )

    def test_trim_rejects_extra_range_reaching_its_boundary(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = _extra_workbook()
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        extra = [{**_extra_sheets_payload()[0], "copy_range": "A1:B7"}]
        with self.assertRaises(TestWriteError) as caught:
            writer._trim_new_copy("copy", _extracted_payload(extra_sheets=extra))
        self.assertIn("boundary row", str(caught.exception))
        cli.delete_rows.assert_not_called()
        cli.delete_sheet.assert_not_called()

    def test_trim_validates_extra_tab_before_any_destructive_call(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = _extra_workbook(with_extra=False)
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload(extra_sheets=_extra_sheets_payload())
        with self.assertRaises(TestWriteError):
            writer._trim_new_copy("copy", payload)
        cli.unhide_sheet.assert_not_called()
        cli.preflight.assert_not_called()
        cli.delete_rows.assert_not_called()
        cli.delete_sheet.assert_not_called()

    def test_trim_rejects_extra_copy_missing_scanned_rows(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = _extra_workbook(extra_row_count=5)
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload(extra_sheets=_extra_sheets_payload())
        with self.assertRaises(TestWriteError):
            writer._trim_new_copy("copy", payload)
        cli.delete_sheet.assert_not_called()
        cli.delete_rows.assert_not_called()

    def test_trim_fails_closed_on_unscanned_extra_size_tab(self) -> None:
        """A size tab present in the copy but absent from the report's
        retention set is never trimmed away: the scan is stale, fail closed."""
        cli = Mock()
        cli.workbook_info.return_value = _extra_workbook()
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        # Report captured companion only; the 尺寸&工艺 tab is unscanned.
        with self.assertRaises(TestWriteError) as caught:
            writer._trim_new_copy("copy", _extracted_payload())
        self.assertIn("fresh scan", str(caught.exception))
        cli.unhide_sheet.assert_not_called()
        cli.preflight.assert_not_called()
        cli.delete_rows.assert_not_called()
        cli.delete_sheet.assert_not_called()

    def test_verify_accepts_extras_and_reports_each_tab(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 16,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "old-size",
                    "title": "尺寸&工艺",
                    "row_count": 6,
                    "column_count": 10,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 2,
                    "column_count": 4,
                    "float_image_count": 0,
                },
            ],
        }
        primary_rows = [["款号", "AR007F27"] + [""] * 14]
        primary_rows.extend([[""] * 16 for _ in range(10)])
        extra_grid = [[""] * 10 for _ in range(6)]
        extra_grid[0] = ["款号", "AR007F27"] + [""] * 8
        extra_grid[5][1] = "样衣备注"
        extra_csv_rows = [row[:2] for row in extra_grid]
        companion_rows = [["尺码", "S", "M", "L"], ["胸围", "90", "94", "98"]]
        remote_by_sheet = {
            "size": primary_rows,
            "old-size": extra_grid,
            "chart": companion_rows,
        }
        cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
            "annotated_csv": _annotated_csv_slice(remote_by_sheet[sheet_id], a1_range)
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload(extra_sheets=_extra_sheets_payload())
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(
                Path(directory),
                primary_rows,
                companion_rows,
                extra_rows=[extra_csv_rows],
            )
            result = writer._verify("target", "source", payload, Path(directory))
        self.assertEqual(len(result["extra_sheets"]), 1)
        extra_verification = result["extra_sheets"][0]
        self.assertEqual(extra_verification["sheet_name"], "尺寸&工艺")
        self.assertEqual(extra_verification["verified_range"], "A1:B6")
        self.assertEqual(extra_verification["verified_rows"], 6)
        self.assertEqual(extra_verification["image_count"], 0)
        self.assertEqual(extra_verification["merged_cells_count"], 0)
        self.assertEqual(extra_verification["boundary_row"], 7)
        old_size_ranges = [
            call.args[2] for call in cli.csv_get.call_args_list if call.args[1] == "old-size"
        ]
        # The trimmed tab's whole grid is read, not just the compact range.
        self.assertEqual(old_size_ranges, ["A1:J6"])

    def test_verify_flags_missing_extra_tab_as_worksheet_structure_mismatch(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = _extra_workbook(with_extra=False)
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload(extra_sheets=_extra_sheets_payload())
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(Path(directory), [[""] * 16 for _ in range(11)])
            with self.assertRaises(TargetContentMismatch) as caught:
                writer._verify("target", "source", payload, Path(directory))
        self.assertIn("worksheets", str(caught.exception))

    def test_verify_fails_when_extra_content_differs(self) -> None:
        """A single-cell edit inside an extra tab must fail verification so the
        target is really updated instead of being declared unchanged."""
        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 16,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "old-size",
                    "title": "尺寸&工艺",
                    "row_count": 6,
                    "column_count": 10,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 2,
                    "column_count": 4,
                    "float_image_count": 0,
                },
            ],
        }
        primary_rows = [["款号", "AR007F27"] + [""] * 14]
        primary_rows.extend([[""] * 16 for _ in range(10)])
        extra_grid = [[""] * 10 for _ in range(6)]
        extra_grid[0] = ["款号", "AR007F27"] + [""] * 8
        # Target kept the pre-edit value; the scanned CSV carries the new one.
        extra_grid[5][1] = "退改前旧备注"
        extra_csv_rows = [[""] * 2 for _ in range(6)]
        extra_csv_rows[0] = ["款号", "AR007F27"]
        extra_csv_rows[5] = ["", "退改前工艺留档"]
        companion_rows = [["尺码", "S", "M", "L"], ["胸围", "90", "94", "98"]]
        remote_by_sheet = {
            "size": primary_rows,
            "old-size": extra_grid,
            "chart": companion_rows,
        }
        cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
            "annotated_csv": _annotated_csv_slice(remote_by_sheet[sheet_id], a1_range)
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload(extra_sheets=_extra_sheets_payload())
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(
                Path(directory),
                primary_rows,
                companion_rows,
                extra_rows=[extra_csv_rows],
            )
            with self.assertRaises(TargetContentMismatch) as caught:
                writer._verify("target", "source", payload, Path(directory))
        message = str(caught.exception)
        self.assertIn("尺寸&工艺", message)
        self.assertIn("row 6 column 2", message)

    def test_verify_rejects_target_extra_that_keeps_rows_below_boundary(self) -> None:
        """An old full-page extra copy still carrying the boundary row and the
        notes below it must fail verification so a cropped copy replaces it."""
        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 16,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "old-size",
                    "title": "尺寸&工艺",
                    "row_count": 20,
                    "column_count": 10,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 2,
                    "column_count": 4,
                    "float_image_count": 0,
                },
            ],
        }
        primary_rows = [["款号", "AR007F27"] + [""] * 14]
        primary_rows.extend([[""] * 16 for _ in range(10)])
        full_extra_grid = [[""] * 10 for _ in range(20)]
        full_extra_grid[0] = ["款号", "AR007F27"] + [""] * 8
        full_extra_grid[5][1] = "样衣备注"
        full_extra_grid[6][0] = "裁床要求"
        full_extra_grid[10][1] = "退改前工艺留档"
        cropped_extra_rows = [[""] * 2 for _ in range(6)]
        cropped_extra_rows[0] = ["款号", "AR007F27"]
        cropped_extra_rows[5] = ["", "样衣备注"]
        companion_rows = [["尺码", "S", "M", "L"], ["胸围", "90", "94", "98"]]
        remote_by_sheet = {
            "size": primary_rows,
            "old-size": full_extra_grid,
            "chart": companion_rows,
        }
        cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
            "annotated_csv": _annotated_csv_slice(remote_by_sheet[sheet_id], a1_range)
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload(extra_sheets=_extra_sheets_payload())
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(
                Path(directory),
                primary_rows,
                companion_rows,
                extra_rows=[cropped_extra_rows],
            )
            with self.assertRaises(TargetContentMismatch) as caught:
                writer._verify("target", "source", payload, Path(directory))
        self.assertIn("尺寸&工艺", str(caught.exception))
        self.assertIn("compact range", str(caught.exception))

    def test_verify_rejects_boundary_label_left_in_cropped_extra(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 16,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "old-size",
                    "title": "尺寸&工艺",
                    "row_count": 6,
                    "column_count": 10,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 2,
                    "column_count": 4,
                    "float_image_count": 0,
                },
            ],
        }
        primary_rows = [["款号", "AR007F27"] + [""] * 14]
        primary_rows.extend([[""] * 16 for _ in range(10)])
        stale_extra_grid = [[""] * 10 for _ in range(6)]
        stale_extra_grid[0] = ["款号", "AR007F27"] + [""] * 8
        stale_extra_grid[5][0] = "裁床要求"
        extra_csv_rows = [[""] * 2 for _ in range(6)]
        extra_csv_rows[0] = ["款号", "AR007F27"]
        extra_csv_rows[5] = ["裁床要求", ""]
        companion_rows = [["尺码", "S", "M", "L"], ["胸围", "90", "94", "98"]]
        remote_by_sheet = {
            "size": primary_rows,
            "old-size": stale_extra_grid,
            "chart": companion_rows,
        }
        cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
            "annotated_csv": _annotated_csv_slice(remote_by_sheet[sheet_id], a1_range)
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload(extra_sheets=_extra_sheets_payload())
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(
                Path(directory),
                primary_rows,
                companion_rows,
                extra_rows=[extra_csv_rows],
            )
            with self.assertRaises(TargetContentMismatch) as caught:
                writer._verify("target", "source", payload, Path(directory))
        self.assertIn("Boundary label remains", str(caught.exception))

    def test_verify_cropped_extra_does_not_assert_whole_tab_counts(self) -> None:
        """Crop-time scan totals span the whole source tab, so target-side
        merge/image counts after the trim are reported but never asserted."""
        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 16,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "old-size",
                    "title": "尺寸&工艺",
                    "row_count": 6,
                    "column_count": 10,
                    "float_image_count": 2,
                    "merged_cells_count": 3,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 2,
                    "column_count": 4,
                    "float_image_count": 0,
                },
            ],
        }
        primary_rows = [["款号", "AR007F27"] + [""] * 14]
        primary_rows.extend([[""] * 16 for _ in range(10)])
        extra_grid = [[""] * 10 for _ in range(6)]
        extra_grid[0] = ["款号", "AR007F27"] + [""] * 8
        extra_grid[5][1] = "样衣备注"
        extra_csv_rows = [row[:2] for row in extra_grid]
        companion_rows = [["尺码", "S", "M", "L"], ["胸围", "90", "94", "98"]]
        remote_by_sheet = {
            "size": primary_rows,
            "old-size": extra_grid,
            "chart": companion_rows,
        }
        cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
            "annotated_csv": _annotated_csv_slice(remote_by_sheet[sheet_id], a1_range)
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload(extra_sheets=_extra_sheets_payload())
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(
                Path(directory),
                primary_rows,
                companion_rows,
                extra_rows=[extra_csv_rows],
            )
            result = writer._verify("target", "source", payload, Path(directory))
        extra_verification = result["extra_sheets"][0]
        self.assertEqual(extra_verification["image_count"], 2)
        self.assertEqual(extra_verification["merged_cells_count"], 3)

    def test_verify_target_extra_incomplete_metadata_is_operational_error(self) -> None:
        """Incomplete target-side extra metadata is operational, not a content
        mismatch: it must not trigger update or prune."""
        cli = Mock()
        cli.workbook_info.return_value = {
            "revision": "9",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 16,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "old-size",
                    "title": "尺寸&工艺",
                    "row_count": 0,
                    "column_count": 10,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 2,
                    "column_count": 4,
                    "float_image_count": 0,
                },
            ],
        }
        primary_rows = [["款号", "AR007F27"] + [""] * 14]
        primary_rows.extend([[""] * 16 for _ in range(10)])
        companion_rows = [["尺码", "S", "M", "L"], ["胸围", "90", "94", "98"]]
        cli.csv_get.side_effect = lambda token, sheet_id, a1_range: {
            "annotated_csv": _annotated_csv(primary_rows)
            if sheet_id == "size"
            else _annotated_csv(companion_rows)
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        payload = _extracted_payload(extra_sheets=_extra_sheets_payload())
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(
                Path(directory), primary_rows, companion_rows, extra_rows=[[]]
            )
            with self.assertRaises(Exception) as caught:
                writer._verify("target", "source", payload, Path(directory))
        self.assertNotIsInstance(caught.exception, TargetContentMismatch)
        self.assertIsInstance(caught.exception, TestWriteError)
        self.assertIn("incomplete grid metadata", str(caught.exception))

    def test_extra_only_edit_creates_updated_copy_and_prunes_old_version(self) -> None:
        cli = Mock()
        cli.copy_sheet.return_value = {
            "token": "new-copy",
            "url": "https://example.feishu.cn/sheets/new-copy",
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        item = {
            "source": {"token": "source", "item_type": "sheet"},
            "extracted": _extracted_payload(extra_sheets=_extra_sheets_payload()),
            "planned_test_filename": "AR007F27尺寸表20261205",
        }
        with tempfile.TemporaryDirectory() as directory:
            with (
                patch.object(
                    writer,
                    "_verify",
                    side_effect=[
                        TargetContentMismatch(
                            "extra size sheet 尺寸&工艺 does not match preview CSV"
                        ),
                        {"verified_range": "A1:P11"},
                    ],
                ),
                patch.object(writer, "_trim_new_copy"),
            ):
                result = writer._write_one(
                    item,
                    Path(directory),
                    "folder",
                    {"AR007F27尺寸表20261128": [{"token": "old-two-tab", "type": "sheet"}]},
                )
        self.assertEqual(result["status"], "updated")
        self.assertEqual(
            [row["token"] for row in result["removed_old_versions"]],
            ["old-two-tab"],
        )
        cli.delete_file.assert_called_once_with("old-two-tab", "sheet")


class LegacyReportGuardTests(unittest.TestCase):
    """Reports generated before companion support lack the ``companion`` key.
    They must never replace or prune a verified two-tab target, nor trim an
    unscanned exact 尺码表 tab away."""

    @staticmethod
    def _legacy_item() -> dict:
        return {
            "source": {"token": "source", "item_type": "sheet"},
            # No "companion" key at all: a truly legacy report.
            "extracted": {"style_no": "AR007F27", "alias": "2026-11-24退改更新尺寸表"},
            "planned_test_filename": "AR007F27尺寸表20261205",
        }

    def test_legacy_report_is_rejected_when_source_now_has_companion(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = _mixed_workbook()
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        item = self._legacy_item()
        with tempfile.TemporaryDirectory() as directory:
            with self.assertRaises(TestWriteError) as caught:
                writer._write_one(
                    item,
                    Path(directory),
                    "folder",
                    {"AR007F27尺寸表20261204": [{"token": "two-tab-target", "type": "sheet"}]},
                )
        self.assertIn("fresh scan", str(caught.exception))
        # Read-only guard: no copy, no delete, no destructive call, and the
        # verified two-tab target stays untouched.
        cli.copy_sheet.assert_not_called()
        cli.delete_file.assert_not_called()
        cli.delete_sheet.assert_not_called()
        workbook_info_tokens = [call.args[0] for call in cli.workbook_info.call_args_list]
        self.assertEqual(workbook_info_tokens, ["source"])

    def test_legacy_report_is_rejected_when_source_now_has_extra_size_tabs(self) -> None:
        """A pre-extra-support report must not write while the source holds an
        uncaptured 「尺寸/尺码」-titled tab: the guarded write refuses before
        any copy, trim or delete, keeping verified targets untouched."""
        cli = Mock()
        cli.workbook_info.return_value = _extra_workbook()
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        item = self._legacy_item()
        with tempfile.TemporaryDirectory() as directory:
            with self.assertRaises(TestWriteError) as caught:
                writer._write_one(
                    item,
                    Path(directory),
                    "folder",
                    {"AR007F27尺寸表20261204": [{"token": "two-tab-target", "type": "sheet"}]},
                )
        self.assertIn("fresh scan", str(caught.exception))
        cli.copy_sheet.assert_not_called()
        cli.delete_file.assert_not_called()
        cli.delete_sheet.assert_not_called()
        workbook_info_tokens = [call.args[0] for call in cli.workbook_info.call_args_list]
        self.assertEqual(workbook_info_tokens, ["source"])

    def test_legacy_report_with_single_tab_source_still_updates(self) -> None:
        """Single-tab-only legacy flow is preserved when the source really has
        no separate exact 尺码表 tab."""
        cli = Mock()
        cli.workbook_info.return_value = _mixed_workbook(with_companion=False)
        cli.copy_sheet.return_value = {
            "token": "new-copy",
            "url": "https://example.feishu.cn/sheets/new-copy",
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        with tempfile.TemporaryDirectory() as directory:
            with (
                patch.object(
                    writer,
                    "_verify",
                    side_effect=[
                        TargetContentMismatch("content changed"),
                        {"verified_range": "A1:P11"},
                    ],
                ),
                patch.object(writer, "_trim_new_copy"),
            ):
                result = writer._write_one(
                    self._legacy_item(),
                    Path(directory),
                    "folder",
                    {"AR007F27尺寸表20261128": [{"token": "old", "type": "sheet"}]},
                )
        self.assertEqual(result["status"], "updated")
        self.assertEqual(
            [row["token"] for row in result["removed_old_versions"]], ["old"]
        )

    def test_fresh_report_with_explicit_null_skips_source_check(self) -> None:
        """Fresh reports always carry the companion key (even as null); the
        read-only source metadata check costs no extra API call for them."""
        cli = Mock()
        cli.workbook_info.return_value = _mixed_workbook()
        cli.copy_sheet.return_value = {"token": "new-copy"}
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        item = {
            "source": {"token": "source", "item_type": "sheet"},
            "extracted": {**_extracted_payload(with_companion=False), "companion": None, "extra_sheets": []},
            "planned_test_filename": "AR007F27尺寸表20261205",
        }
        with tempfile.TemporaryDirectory() as directory:
            with (
                patch.object(writer, "_verify", return_value={"ok": True}),
                patch.object(writer, "_trim_new_copy"),
            ):
                writer._write_one(item, Path(directory), "folder", {})
        workbook_info_tokens = [call.args[0] for call in cli.workbook_info.call_args_list]
        self.assertNotIn("source", workbook_info_tokens)

    def test_xlsx_source_skips_companion_guard(self) -> None:
        cli = Mock()
        cli.import_workbook_file.return_value = {"token": "imported", "type": "sheet"}
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        item = {
            "source": {"token": "xlsx-file", "item_type": "file", "name": "YT657.xlsx"},
            "extracted": {"style_no": "YT657", "alias": "尺寸表"},
            "planned_test_filename": "YT657尺寸表20261205",
        }
        with tempfile.TemporaryDirectory() as directory:
            with (
                patch.object(writer, "_verify", return_value={"ok": True}),
                patch.object(writer, "_trim_new_copy"),
            ):
                result = writer._write_one(item, Path(directory), "folder", {})
        self.assertEqual(result["status"], "created")
        cli.workbook_info.assert_not_called()


class FailedCopyCleanupTests(unittest.TestCase):
    """A freshly created owned copy that fails trim or verify is moved to the
    trash (narrowly scoped), while valid historical targets stay untouched."""

    @staticmethod
    def _writer_and_item():
        cli = Mock()
        cli.owned_copy_tokens = {"fresh-copy"}
        cli.copy_sheet.return_value = {
            "token": "fresh-copy",
            "type": "sheet",
            "url": "https://example.feishu.cn/sheets/fresh-copy",
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        item = {
            "source": {"token": "source", "item_type": "sheet"},
            "extracted": _extracted_payload(),
            "planned_test_filename": "AR007F27尺寸表20261205",
        }
        existing = {"AR007F27尺寸表20261128": [{"token": "old-good", "type": "sheet"}]}
        return cli, writer, item, existing

    def test_trim_failure_discards_fresh_copy_and_keeps_history(self) -> None:
        cli, writer, item, existing = self._writer_and_item()
        with tempfile.TemporaryDirectory() as directory:
            with (
                patch.object(
                    writer, "_verify", side_effect=TargetContentMismatch("content changed")
                ),
                patch.object(
                    writer, "_trim_new_copy", side_effect=TestWriteError("trim exploded")
                ) as trim,
            ):
                with self.assertRaises(TestWriteError):
                    writer._write_one(item, Path(directory), "folder", existing)
        trim.assert_called_once()
        cli.delete_file.assert_called_once_with("fresh-copy", "sheet")
        cli.delete_file.assert_any_call("fresh-copy", "sheet")
        # The old historical target was never pruned.
        deleted = [call.args[0] for call in cli.delete_file.call_args_list]
        self.assertNotIn("old-good", deleted)

    def test_verify_failure_discards_fresh_copy_and_keeps_history(self) -> None:
        cli, writer, item, existing = self._writer_and_item()
        with tempfile.TemporaryDirectory() as directory:
            with (
                patch.object(
                    writer,
                    "_verify",
                    side_effect=[
                        TargetContentMismatch("content changed"),
                        TargetContentMismatch("fresh copy does not match"),
                    ],
                ),
                patch.object(writer, "_trim_new_copy"),
            ):
                with self.assertRaises(TargetContentMismatch):
                    writer._write_one(item, Path(directory), "folder", existing)
        cli.delete_file.assert_called_once_with("fresh-copy", "sheet")
        deleted = [call.args[0] for call in cli.delete_file.call_args_list]
        self.assertNotIn("old-good", deleted)

    def test_cleanup_failure_is_reported_alongside_original_error(self) -> None:
        cli, writer, item, existing = self._writer_and_item()
        cli.delete_file.side_effect = TestWriteError("trash unavailable")
        with tempfile.TemporaryDirectory() as directory:
            with (
                patch.object(
                    writer, "_verify", side_effect=TargetContentMismatch("content changed")
                ),
                patch.object(
                    writer, "_trim_new_copy", side_effect=TestWriteError("trim exploded")
                ),
            ):
                with self.assertRaises(TestWriteError) as caught:
                    writer._write_one(item, Path(directory), "folder", existing)
        self.assertIn("trim exploded", str(caught.exception))
        self.assertIn("trash unavailable", str(caught.exception))

    def test_unowned_target_failure_is_kept_not_deleted(self) -> None:
        """Same-name targets that were not created by this call are never
        cleaned up: a stale body is reported and kept for the next day."""
        cli = Mock()
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        item = {
            "source": {"token": "source", "item_type": "sheet"},
            "extracted": _extracted_payload(),
            "planned_test_filename": "AR007F27尺寸表20261205",
        }
        with tempfile.TemporaryDirectory() as directory:
            with (
                patch.object(
                    writer,
                    "_migrate_target_sheet_names",
                    return_value={
                        "workbook": {"sheets": [{"title": "尺寸表1.0-2026.11.24"}]}
                    },
                ),
                patch.object(
                    writer,
                    "_verify_resolved_content",
                    side_effect=TargetContentMismatch("Target today has 1 worksheets"),
                ),
            ):
                result = writer._write_one(
                    item,
                    Path(directory),
                    "folder",
                    {"AR007F27尺寸表20261205": [{"token": "today", "type": "sheet"}]},
                )
        self.assertEqual(result["status"], "renamed_content_stale")
        self.assertEqual(result["target_token"], "today")
        self.assertEqual(result["content_mismatch"], "Target today has 1 worksheets")
        cli.delete_file.assert_not_called()
        cli.copy_sheet.assert_not_called()


class TrimStrayCompanionTests(unittest.TestCase):
    """Trim of an online copy must refuse to delete an exact 尺码表 tab that
    the scan did not capture (source changed between scan and copy, or a
    legacy report missed it)."""

    def test_trim_fails_closed_on_unscanned_companion_tab(self) -> None:
        cli = Mock()
        cli.workbook_info.return_value = _mixed_workbook()
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        extracted = _extracted_payload(with_companion=False)
        with self.assertRaises(TestWriteError) as caught:
            writer._trim_new_copy("copy", extracted)
        self.assertIn("fresh scan", str(caught.exception))
        cli.unhide_sheet.assert_not_called()
        cli.preflight.assert_not_called()
        cli.delete_rows.assert_not_called()
        cli.delete_sheet.assert_not_called()

    def test_trim_fails_closed_on_second_tab_named_like_primary(self) -> None:
        """Even when the primary tab itself is the exact 尺码表, a second tab
        with the same normalized title is never silently deleted."""
        cli = Mock()
        cli.workbook_info.return_value = {
            "sheets": [
                {"sheet_id": "chart-main", "title": "尺码表", "row_count": 40, "column_count": 16},
                {"sheet_id": "chart-dup", "title": "尺码表 ", "row_count": 5, "column_count": 4},
            ]
        }
        writer = DepartmentTestWriter(cli, "example.feishu.cn", "Asia/Shanghai")
        extracted = {
            "alias": "尺码表",
            "boundary_row": 12,
            "copy_range": "A1:P11",
            "companion": None,
        }
        with self.assertRaises(TestWriteError):
            writer._trim_new_copy("copy", extracted)
        cli.delete_sheet.assert_not_called()


class StatefulFakeCLI:
    """In-memory lark-cli double with real mutable state: folder listing,
    workbooks, grids, copies and trash. csv-get honors the requested A1 range
    (base-26, AA-aware) and enforces the sheet's real column width; trim and
    verify run against genuine mutations, not canned mock responses."""

    def __init__(self) -> None:
        self.folder_files: list[dict] = []
        self.workbooks: dict[str, dict] = {}
        self.grids: dict[tuple[str, str], list[list[str]]] = {}
        self.owned_copy_tokens: set[str] = set()
        self.trash: list[str] = []
        self.copy_hook = None  # optional copy corruption for failure runs

    def inspect_folder(self, domain: str, token: str) -> dict:
        return {"type": "folder", "title": "尺寸表"}

    def list_folder(self, token: str) -> list[dict]:
        return [dict(file) for file in self.folder_files]

    def delete_file(self, token: str, file_type: str = "sheet") -> None:
        self.folder_files = [file for file in self.folder_files if file["token"] != token]
        self.trash.append(token)

    def copy_sheet(self, source_token: str, folder_token: str, name: str) -> dict:
        token = f"copy-{len(self.owned_copy_tokens) + len(self.trash) + 1}"
        source = self.workbooks[source_token]
        sheets: list[dict] = []
        for sheet in source["sheets"]:
            new_id = f"{token}-{sheet['sheet_id']}"
            sheets.append({**sheet, "sheet_id": new_id})
            self.grids[(token, new_id)] = [list(row) for row in self.grids[(source_token, sheet["sheet_id"])]]
        book = {"revision": "0", "sheets": sheets}
        if self.copy_hook is not None:
            self.copy_hook(book)
        self.workbooks[token] = book
        entry = {"name": name, "token": token, "type": "sheet", "url": f"https://fake/sheets/{token}"}
        self.folder_files.append(entry)
        self.owned_copy_tokens.add(token)
        return dict(entry)

    def workbook_info(self, token: str) -> dict:
        return self.workbooks[token]

    def csv_get(self, token: str, sheet_id: str, a1_range: str) -> dict:
        rows = self.grids[(token, sheet_id)]
        first_part, _, last_part = a1_range.partition(":")
        first_row = int(first_part[1:])
        last_letters = "".join(character for character in last_part if character.isalpha())
        last_row = int("".join(character for character in last_part if character.isdigit()))
        last_column = 0
        for letter in last_letters:
            last_column = last_column * 26 + ord(letter) - 64
        sheet_width = max((len(row) for row in rows), default=0)
        assert last_column <= sheet_width, f"{a1_range} exceeds width {sheet_width}"
        subset: list[list[str]] = []
        for row_number in range(first_row, last_row + 1):
            row = list(rows[row_number - 1])[:last_column] if row_number <= len(rows) else []
            row.extend([""] * (last_column - len(row)))
            subset.append(row)
        return {"has_more": False, "annotated_csv": _annotated_csv(subset, first_row)}

    def preflight(self, token: str, sheet_id: str, row_count: int, column_name: str) -> None:
        pass

    def set_cell_value(self, token: str, sheet_id: str, coordinate: str, value: str) -> None:
        assert token in self.owned_copy_tokens, f"non-owned cell write: {token}"
        match = __import__("re").fullmatch(r"([A-Z]+)(\d+)", coordinate)
        assert match, coordinate
        column = 0
        for letter in match.group(1):
            column = column * 26 + ord(letter) - 64
        row_number = int(match.group(2))
        grid = self.grids[(token, sheet_id)]
        while len(grid) < row_number:
            grid.append([])
        row = grid[row_number - 1]
        while len(row) < column:
            row.append("")
        row[column - 1] = value

    def delete_rows(self, token: str, sheet_id: str, row_range: str) -> None:
        first, last = (int(value) for value in row_range.split(":"))
        grid = self.grids[(token, sheet_id)]
        self.grids[(token, sheet_id)] = grid[: first - 1] + grid[last:]
        for sheet in self.workbooks[token]["sheets"]:
            if sheet["sheet_id"] == sheet_id:
                sheet["row_count"] = len(self.grids[(token, sheet_id)])

    def clear_row(self, token: str, sheet_id: str, column_count: int) -> None:
        assert token in self.owned_copy_tokens, f"non-owned cell clear: {token}"
        grid = self.grids[(token, sheet_id)]
        assert grid, "cannot clear first row of an empty grid"
        grid[0] = [""] * max(len(grid[0]), column_count)

    def delete_sheet(self, token: str, sheet_id: str) -> None:
        book = self.workbooks[token]
        book["sheets"] = [sheet for sheet in book["sheets"] if sheet["sheet_id"] != sheet_id]

    def unhide_sheet(self, token: str, sheet_id: str) -> None:
        for sheet in self.workbooks[token]["sheets"]:
            if sheet["sheet_id"] == sheet_id:
                sheet["is_hidden"] = False

    def rename_sheet(self, token: str, sheet_id: str, title: str) -> None:
        for sheet in self.workbooks[token]["sheets"]:
            if sheet["sheet_id"] == sheet_id:
                sheet["title"] = title
                return
        raise KeyError(sheet_id)

    def move_sheet(self, token: str, sheet_id: str, index: int) -> None:
        sheets = self.workbooks[token]["sheets"]
        position = next(
            position for position, sheet in enumerate(sheets) if sheet["sheet_id"] == sheet_id
        )
        sheet = sheets.pop(position)
        sheets.insert(index, sheet)


class PlannedTabNamingTests(unittest.TestCase):
    """Target tabs carry the planned 尺寸表X.0-日期 names; verification reads
    them back by those names and legacy source titles are renamed in place."""

    def _primary_rows(self) -> list[list[str]]:
        rows = [[""] * 16 for _ in range(11)]
        rows[0] = ["款号", "AR007F27"] + [""] * 14
        return rows

    def _companion_rows(self) -> list[list[str]]:
        return [["尺码", "S", "M", "L"], ["胸围", "90", "94", "98"]]

    def test_verify_renames_legacy_tabs_and_reads_back_new_names(self) -> None:
        cli = StatefulFakeCLI()
        cli.workbooks["target"] = {
            "revision": "1",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "2026-11-24退改更新尺寸表",
                    "row_count": 11,
                    "column_count": 16,
                    "float_image_count": 0,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺码表",
                    "row_count": 2,
                    "column_count": 4,
                    "float_image_count": 0,
                },
            ],
        }
        cli.grids[("target", "size")] = self._primary_rows()
        cli.grids[("target", "chart")] = self._companion_rows()
        extracted = _extracted_payload()
        plan = assess_sheet_naming(
            extracted,
            page_rows={"尺码表": [["日期", "2026/11/24"], ["胸围", "90", "94", "98"]]},
        ).plan
        assert plan is not None
        writer = DepartmentTestWriter(cli, "fake.feishu.cn", "Asia/Shanghai")
        with tempfile.TemporaryDirectory() as directory:
            _write_item_csv(Path(directory), self._primary_rows(), self._companion_rows())
            verification = writer._verify(
                "target",
                "source",
                extracted,
                Path(directory),
                name_plan=plan,
            )
        self.assertEqual(
            [sheet["title"] for sheet in cli.workbooks["target"]["sheets"]],
            ["尺寸表1.0-2026.11.24", "尺寸表2.0-2026.11.24"],
        )
        self.assertEqual(
            verification["target_sheet_names"],
            ["尺寸表1.0-2026.11.24", "尺寸表2.0-2026.11.24"],
        )
        self.assertEqual(verification["sheet_name"], "尺寸表2.0-2026.11.24")
        self.assertEqual(verification["companion_sheet_name"], "尺寸表1.0-2026.11.24")

    def test_trim_resolves_already_planned_titles_and_drops_other_tabs(self) -> None:
        cli = StatefulFakeCLI()
        rows = [[""] * 16 for _ in range(20)]
        rows[0] = ["款号", "AR007F27"] + [""] * 14
        cli.workbooks["target"] = {
            "revision": "1",
            "sheets": [
                {
                    "sheet_id": "size",
                    "title": "尺寸表2.0-2026.11.24",
                    "row_count": 20,
                    "column_count": 16,
                },
                {
                    "sheet_id": "chart",
                    "title": "尺寸表1.0-2026.11.24",
                    "row_count": 2,
                    "column_count": 4,
                },
                {"sheet_id": "bom", "title": "大货BOM", "row_count": 5, "column_count": 4},
            ],
        }
        cli.grids[("target", "size")] = rows
        cli.grids[("target", "chart")] = self._companion_rows()
        cli.grids[("target", "bom")] = [[""] * 4 for _ in range(5)]
        extracted = _extracted_payload()
        plan = assess_sheet_naming(
            extracted,
            page_rows={"尺码表": [["日期", "2026/11/24"], ["胸围", "90", "94", "98"]]},
        ).plan
        assert plan is not None
        writer = DepartmentTestWriter(cli, "fake.feishu.cn", "Asia/Shanghai")
        writer._trim_new_copy("target", extracted, plan)
        self.assertEqual(
            [sheet["title"] for sheet in cli.workbooks["target"]["sheets"]],
            ["尺寸表2.0-2026.11.24", "尺寸表1.0-2026.11.24"],
        )
        self.assertEqual(
            len(cli.grids[("target", "size")]),
            int(extracted["boundary_row"]) - 1,
        )


class StatefulFakeAcceptanceTests(unittest.TestCase):
    """End-to-end through the real trim/verify/prune path with a stateful
    fake: older one-tab target updates to a complete two-tab copy, the old
    version is pruned only after validation, the next run stays unchanged,
    and a failing fresh copy is discarded while the good target survives."""

    STYLE = "AR007F27"
    DEPARTMENT = "运营一部（童装1部）"
    PRIMARY_TITLE = "2026-11-24退改更新尺寸表"

    def _build_world(
        self,
        directory: Path,
        *,
        with_extra_date: bool = True,
        with_companion_date: bool = True,
        extra_date: str = "2026/08/03",
        companion_date: str = "2026/11/24",
    ) -> tuple[StatefulFakeCLI, Path, Path, StatefulFakeCLI]:
        cli = StatefulFakeCLI()
        # Source workbook mirroring AR0024S27: 下单表 / 退改更新尺寸表 /
        # 尺寸&工艺(退改前) / 尺码表 / 大货BOM — two size pages plus companion.
        cli.workbooks["source-workbook"] = {
            "revision": "41",
            "sheets": [
                {"sheet_id": "order", "title": "下单表", "row_count": 10, "column_count": 5},
                {"sheet_id": "size", "title": self.PRIMARY_TITLE, "row_count": 40, "column_count": 16},
                {"sheet_id": "old-size", "title": "尺寸&工艺", "row_count": 20, "column_count": 10},
                {"sheet_id": "chart", "title": "尺码表", "row_count": 30, "column_count": 8},
                {"sheet_id": "bom", "title": "大货BOM", "row_count": 50, "column_count": 9},
            ],
        }
        size = [[""] * 16 for _ in range(40)]
        size[0] = ["款号", "AR007F27"] + [""] * 14
        size[11][0] = "裁床要求"
        old_size = [[""] * 10 for _ in range(20)]
        old_size[0][0] = "款号"
        old_size[0][1] = "AR007F27"
        if with_extra_date:
            old_size[1][0] = "制单日期"
            old_size[1][1] = extra_date
        old_size[5][1] = "样衣备注"
        old_size[6][0] = "裁床要求"
        old_size[10][1] = "退改前工艺留档"
        chart = [[""] * 8 for _ in range(30)]
        chart[0] = ["尺码", "S", "M", "L", "", "", "", ""]
        if with_companion_date:
            chart[1] = ["日期", companion_date, "", "", "", "", "", ""]
        else:
            chart[1] = ["胸围", "90", "94", "98", "", "", "", ""]
        cli.grids[("source-workbook", "order")] = [[""] * 5 for _ in range(10)]
        cli.grids[("source-workbook", "size")] = size
        cli.grids[("source-workbook", "old-size")] = old_size
        cli.grids[("source-workbook", "chart")] = chart
        cli.grids[("source-workbook", "bom")] = [[""] * 9 for _ in range(50)]
        # Historical one-tab target from before companion support.
        cli.workbooks["old-target"] = {
            "revision": "3",
            "sheets": [
                {"sheet_id": "old-size-target", "title": self.PRIMARY_TITLE, "row_count": 11, "column_count": 16}
            ],
        }
        cli.grids[("old-target", "old-size-target")] = [list(row) for row in size[:11]]
        cli.folder_files.append(
            {
                "name": "AR007F27尺寸表20261128",
                "token": "old-target",
                "type": "sheet",
                "url": "https://fake/sheets/old-target",
            }
        )

        # Fresh-scan report artifacts (extract CSVs + preview.json).
        primary_rows = size[:11]
        companion_rows = [row[:4] for row in chart[:2]]
        extra_csv_rows = [row[:2] for row in old_size[:6]]
        items_dir = directory / "items"
        items_dir.mkdir()
        _write_item_csv(
            items_dir,
            primary_rows,
            companion_rows,
            style_no=self.STYLE,
            source_token="source-workbook",
            extra_rows=[extra_csv_rows],
        )
        extracted = _extracted_payload(
            extra_sheets=[
                {
                    "title": "尺寸&工艺",
                    "copy_range": "A1:B6",
                    "boundary_row": 7,
                    "merged_cells_count": 0,
                    "image_count": 0,
                }
            ]
        )
        report = {
            "items": [
                {
                    "department": self.DEPARTMENT,
                    "action": "更新",
                    "source": {
                        "token": "source-workbook",
                        "item_type": "sheet",
                        "name": "AR007F27--YZ生产工艺单",
                    },
                    "extracted": extracted,
                    "planned_test_filename": "AR007F27尺寸表20261205",
                }
            ]
        }
        report_path = directory / "preview.json"
        report_path.write_text(json.dumps(report, ensure_ascii=False), encoding="utf-8")
        manifest_dir = directory / "manifests"
        return cli, report_path, manifest_dir, cli

    def _run_write(self, cli, report_path: Path, manifest_dir: Path):
        writer = DepartmentTestWriter(cli, "fake.feishu.cn", "Asia/Shanghai")
        return writer.write(
            report_path,
            self.DEPARTMENT,
            "folder-token",
            "尺寸表",
            manifest_dir,
        )

    def test_one_tab_target_updates_to_three_tabs_then_stays_unchanged(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            cli, report_path, manifest_dir, _ = self._build_world(Path(directory))

            # Run 1: historical one-tab target fails verification, fresh
            # three-tab copy (primary + extra + companion) is trimmed, verified,
            # and the old version is pruned.
            manifest_path, results = self._run_write(cli, report_path, manifest_dir)
            self.assertEqual(len(results), 1)
            self.assertEqual(results[0]["status"], "updated")
            self.assertEqual(
                results[0]["removed_old_versions"],
                [{"name": "AR007F27尺寸表20261128", "token": "old-target"}],
            )
            self.assertEqual(cli.trash, ["old-target"])
            self.assertEqual(
                [file["name"] for file in cli.folder_files], ["AR007F27尺寸表20261205"]
            )
            new_token = results[0]["target_token"]
            book = cli.workbooks[new_token]
            self.assertEqual(results[0]["tab_naming"], "planned")
            self.assertEqual(results[0]["naming_uncertainty_count"], 0)
            self.assertEqual(
                [sheet["title"] for sheet in book["sheets"]],
                [
                    "尺寸表1.0-2026.08.03",
                    "尺寸表2.0-2026.11.24",
                    "尺寸表3.0-2026.11.24",
                ],
            )
            size_sheet = book["sheets"][2]
            self.assertEqual(size_sheet["row_count"], 11)
            trimmed_grid = cli.grids[(new_token, size_sheet["sheet_id"])]
            self.assertEqual(len(trimmed_grid), 11)
            self.assertEqual(trimmed_grid[0][:2], ["款号", "AR007F27"])
            # The extra tab is cropped at its own 裁床要求 boundary: the
            # boundary row and the pre-revision notes below it are gone.
            extra_sheet = book["sheets"][0]
            extra_grid = cli.grids[(new_token, extra_sheet["sheet_id"])]
            self.assertEqual(len(extra_grid), 6)
            self.assertEqual(extra_grid[5][1], "样衣备注")
            self.assertNotIn(
                "裁床要求", [str(cell) for row in extra_grid for cell in row]
            )
            self.assertNotIn(
                "退改前工艺留档", [str(cell) for row in extra_grid for cell in row]
            )
            chart_sheet = book["sheets"][1]
            self.assertEqual(cli.grids[(new_token, chart_sheet["sheet_id"])][1][:2], ["日期", "2026/11/24"])
            self.assertTrue(manifest_path.is_file())
            self.assertEqual(len(results[0]["extra_sheets"]), 1)
            self.assertEqual(results[0]["extra_sheets"][0]["sheet_name"], "尺寸表1.0-2026.08.03")

            # Run 2: the verified three-tab target passes as unchanged; no new
            # copy, no deletion.
            _, results_second = self._run_write(cli, report_path, manifest_dir)
            self.assertEqual(results_second[0]["status"], "existing_verified")
            self.assertEqual(results_second[0]["target_token"], new_token)
            self.assertEqual(results_second[0]["removed_old_versions"], [])
            self.assertEqual(cli.trash, ["old-target"])
            self.assertEqual(len(cli.folder_files), 1)

    def test_metadata_only_pages_use_positional_fallbacks(self) -> None:
        """Undated extra/companion tabs use creation, blank, and modification
        fallbacks by position while content still syncs."""
        with tempfile.TemporaryDirectory() as directory:
            cli, report_path, manifest_dir, _ = self._build_world(
                Path(directory),
                with_extra_date=False,
                with_companion_date=False,
            )
            report = json.loads(report_path.read_text(encoding="utf-8"))
            report["items"][0]["source"]["created_time"] = "1785744240"  # 2026-08-03
            report["items"][0]["source"]["modified_time"] = "1796975150"  # 2026-12-11
            report_path.write_text(json.dumps(report, ensure_ascii=False), encoding="utf-8")

            _, results = self._run_write(cli, report_path, manifest_dir)
            self.assertEqual(results[0]["status"], "updated")
            self.assertEqual(results[0]["tab_naming"], "planned")
            self.assertEqual(results[0]["naming_uncertainty_count"], 0)
            book = cli.workbooks[results[0]["target_token"]]
            self.assertEqual(
                [sheet["title"] for sheet in book["sheets"]],
                [
                    "尺寸表1.0-2026.08.03",
                    "尺寸表2.0",
                    "尺寸表3.0-2026.11.24",
                ],
            )
            self.assertEqual(len(book["sheets"]), 3)
            for sheet in book["sheets"]:
                grid = cli.grids[(results[0]["target_token"], sheet["sheet_id"])]
                self.assertNotIn(
                    "裁床要求", [str(cell) for row in grid for cell in row]
                )

    def test_one_undated_middle_page_gets_no_date(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            cli, report_path, manifest_dir, _ = self._build_world(
                Path(directory), with_companion_date=False
            )
            _, results = self._run_write(cli, report_path, manifest_dir)
            self.assertEqual(results[0]["tab_naming"], "planned")
            self.assertEqual(results[0]["naming_uncertainty_count"], 0)
            book = cli.workbooks[results[0]["target_token"]]
            self.assertEqual(
                [sheet["title"] for sheet in book["sheets"]],
                [
                    "尺寸表1.0-2026.08.03",
                    "尺寸表2.0",
                    "尺寸表3.0-2026.11.24",
                ],
            )

    def test_duplicate_non_primary_dates_are_ordered_by_tabs(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            cli, report_path, manifest_dir, _ = self._build_world(
                Path(directory), companion_date="2026/08/03"
            )
            _, results = self._run_write(cli, report_path, manifest_dir)
            self.assertEqual(results[0]["tab_naming"], "planned")
            self.assertEqual(results[0]["naming_uncertainty_count"], 0)
            book = cli.workbooks[results[0]["target_token"]]
            self.assertEqual(
                [sheet["title"] for sheet in book["sheets"]],
                [
                    "尺寸表1.0-2026.08.03",
                    "尺寸表2.0-2026.08.03",
                    "尺寸表3.0-2026.11.24",
                ],
            )

    def test_matching_legacy_target_is_renamed_in_place_without_new_copy(self) -> None:
        """A verified historical target that still carries the legacy source
        titles is renamed/reordered in place: no new copy, no trash, no prune."""
        with tempfile.TemporaryDirectory() as directory:
            cli, report_path, manifest_dir, _ = self._build_world(Path(directory))
            source_grids = cli.grids
            cli.workbooks["old-target"] = {
                "revision": "3",
                "sheets": [
                    {
                        "sheet_id": "legacy-primary",
                        "title": self.PRIMARY_TITLE,
                        "row_count": 11,
                        "column_count": 16,
                        "float_image_count": 0,
                    },
                    {
                        "sheet_id": "legacy-extra",
                        "title": "尺寸&工艺",
                        "row_count": 6,
                        "column_count": 10,
                    },
                    {
                        "sheet_id": "legacy-chart",
                        "title": "尺码表",
                        "row_count": 2,
                        "column_count": 8,
                        "float_image_count": 0,
                    },
                ],
            }
            cli.grids[("old-target", "legacy-primary")] = [
                list(row) for row in source_grids[("source-workbook", "size")][:11]
            ]
            cli.grids[("old-target", "legacy-extra")] = [
                list(row) for row in source_grids[("source-workbook", "old-size")][:6]
            ]
            cli.grids[("old-target", "legacy-chart")] = [
                list(row) for row in source_grids[("source-workbook", "chart")][:2]
            ]

            _, results = self._run_write(cli, report_path, manifest_dir)
            self.assertEqual(results[0]["status"], "unchanged_verified")
            self.assertEqual(results[0]["target_token"], "old-target")
            self.assertEqual(cli.trash, [])
            self.assertEqual(
                [file["name"] for file in cli.folder_files],
                ["AR007F27尺寸表20261128"],
            )
            self.assertEqual(
                [sheet["title"] for sheet in cli.workbooks["old-target"]["sheets"]],
                [
                    "尺寸表1.0-2026.08.03",
                    "尺寸表2.0-2026.11.24",
                    "尺寸表3.0-2026.11.24",
                ],
            )

    def test_extra_tab_edit_on_new_date_updates_and_prunes(self) -> None:
        """An edit confined to the extra size tab (and its CSV) makes the
        previous multi-tab target mismatch and get replaced by a new dated
        version; the old copy is pruned only after the new one verifies."""
        with tempfile.TemporaryDirectory() as directory:
            cli, report_path, manifest_dir, _ = self._build_world(Path(directory))
            _, results = self._run_write(cli, report_path, manifest_dir)
            day_one_token = results[0]["target_token"]

            # Day 2: the source's pre-revision tab changed in the retained area
            # above its 裁床要求 boundary; the scan and CSV reflect the edit.
            cli.grids[("source-workbook", "old-size")][5][1] = "工艺备注更新"
            report = json.loads(report_path.read_text(encoding="utf-8"))
            report["items"][0]["planned_test_filename"] = "AR007F27尺寸表20261206"
            report_path.write_text(json.dumps(report, ensure_ascii=False), encoding="utf-8")
            extra_csv = report_path.parent / "items" / "AR007F27-source-workbook-extra-0.csv"
            rows = [line.split(",") for line in extra_csv.read_text(encoding="utf-8").splitlines()]
            rows[5][1] = "工艺备注更新"
            extra_csv.write_text(
                "\r\n".join(",".join(row) for row in rows) + "\r\n", encoding="utf-8"
            )

            _, day_two_results = self._run_write(cli, report_path, manifest_dir)
            self.assertEqual(day_two_results[0]["status"], "updated")
            day_two_token = day_two_results[0]["target_token"]
            self.assertNotEqual(day_two_token, day_one_token)
            self.assertEqual(
                [file["name"] for file in cli.folder_files],
                ["AR007F27尺寸表20261206"],
            )
            self.assertEqual(
                cli.trash, ["old-target", day_one_token]
            )
            book = cli.workbooks[day_two_token]
            self.assertEqual(
                [sheet["title"] for sheet in book["sheets"]],
                [
                    "尺寸表1.0-2026.08.03",
                    "尺寸表2.0-2026.11.24",
                    "尺寸表3.0-2026.11.24",
                ],
            )
            extra_sheet = book["sheets"][0]
            self.assertEqual(
                cli.grids[(day_two_token, extra_sheet["sheet_id"])][5][1],
                "工艺备注更新",
            )
            self.assertEqual(
                len(cli.grids[(day_two_token, extra_sheet["sheet_id"])]), 6
            )

    def test_failing_fresh_copy_is_discarded_and_good_target_kept(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            cli, report_path, manifest_dir, _ = self._build_world(Path(directory))
            _, results = self._run_write(cli, report_path, manifest_dir)
            good_token = results[0]["target_token"]
            good_primary = next(
                sheet
                for sheet in cli.workbooks[good_token]["sheets"]
                if sheet["title"] == "尺寸表3.0-2026.11.24"
            )
            good_grid = [
                list(row)
                for row in cli.grids[(good_token, good_primary["sheet_id"])]
            ]

            # Next day: the source companion changed, so the verified target
            # from yesterday mismatches and an update copy is due — but the
            # platform copy loses the companion tab. The fresh copy must fail
            # trim validation, be moved to the trash, and leave the still-valid
            # historical target untouched.
            report = json.loads(report_path.read_text(encoding="utf-8"))
            report["items"][0]["planned_test_filename"] = "AR007F27尺寸表20261206"
            report_path.write_text(json.dumps(report, ensure_ascii=False), encoding="utf-8")
            companion_csv = report_path.parent / "items" / "AR007F27-source-workbook-companion.csv"
            companion_csv.write_text("尺码,S,M,L\r\n胸围,92,94,98\r\n", encoding="utf-8")

            def drop_companion(book: dict) -> None:
                book["sheets"] = [
                    sheet for sheet in book["sheets"] if sheet["title"] != "尺码表"
                ]

            cli.copy_hook = drop_companion
            _, failed_results = self._run_write(cli, report_path, manifest_dir)
            self.assertEqual(failed_results[0]["status"], "failed")
            self.assertIn("尺码表", failed_results[0]["error"])
            # Both the failed fresh copy and nothing else were cleaned up; the
            # good two-tab target remains exactly as validated.
            self.assertEqual(len(cli.trash), 2)
            self.assertNotIn(good_token, cli.trash)
            self.assertEqual(
                sorted(file["token"] for file in cli.folder_files), sorted([good_token])
            )
            self.assertEqual(
                cli.grids[(good_token, good_primary["sheet_id"])],
                good_grid,
            )
            book = cli.workbooks[good_token]
            self.assertEqual(
                [sheet["title"] for sheet in book["sheets"]],
                [
                    "尺寸表1.0-2026.08.03",
                    "尺寸表2.0-2026.11.24",
                    "尺寸表3.0-2026.11.24",
                ],
            )

    def _run_first_day_and_restore_legacy_titles(self, directory: Path):
        """Create today's target, then put its tabs back to legacy source
        titles so the next run must rename them again."""
        cli, report_path, manifest_dir, _ = self._build_world(directory)
        _, first_results = self._run_write(cli, report_path, manifest_dir)
        token = first_results[0]["target_token"]
        legacy_titles = ["尺寸&工艺", "尺码表", self.PRIMARY_TITLE]
        for sheet, title in zip(cli.workbooks[token]["sheets"], legacy_titles):
            sheet["title"] = title
        return cli, report_path, manifest_dir, token

    def test_same_day_rename_with_stale_content_is_reported_and_kept(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            cli, report_path, manifest_dir, token = (
                self._run_first_day_and_restore_legacy_titles(Path(directory))
            )
            primary_sheet = cli.workbooks[token]["sheets"][2]
            grid = cli.grids[(token, primary_sheet["sheet_id"])]
            grid[0][1] = "AR999X99"
            grid_before = [list(row) for row in grid]
            trash_before = list(cli.trash)
            folder_before = [dict(file) for file in cli.folder_files]

            _, results = self._run_write(cli, report_path, manifest_dir)

            self.assertEqual(results[0]["status"], "renamed_content_stale")
            self.assertEqual(results[0]["target_token"], token)
            self.assertIn("do not match preview CSV", results[0]["content_mismatch"])
            self.assertLessEqual(len(results[0]["content_mismatch"]), 500)
            self.assertEqual(results[0]["tab_naming"], "planned")
            self.assertEqual(results[0]["naming_uncertainty_count"], 0)
            expected_titles = [
                "尺寸表1.0-2026.08.03",
                "尺寸表2.0-2026.11.24",
                "尺寸表3.0-2026.11.24",
            ]
            self.assertEqual(
                [sheet["title"] for sheet in cli.workbooks[token]["sheets"]],
                expected_titles,
            )
            self.assertEqual(results[0]["target_sheet_names"], expected_titles)
            # Content was never written: the stale cell survives, and no new
            # copy or old-version prune happened.
            self.assertEqual(
                cli.grids[(token, primary_sheet["sheet_id"])], grid_before
            )
            self.assertEqual(cli.trash, trash_before)
            self.assertEqual(
                [file["name"] for file in cli.folder_files],
                [file["name"] for file in folder_before],
            )

    def test_same_day_rename_with_matching_content_stays_existing_verified(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            cli, report_path, manifest_dir, token = (
                self._run_first_day_and_restore_legacy_titles(Path(directory))
            )
            trash_before = list(cli.trash)

            _, results = self._run_write(cli, report_path, manifest_dir)

            self.assertEqual(results[0]["status"], "existing_verified")
            self.assertEqual(results[0]["target_token"], token)
            self.assertNotIn("content_mismatch", results[0])
            expected_titles = [
                "尺寸表1.0-2026.08.03",
                "尺寸表2.0-2026.11.24",
                "尺寸表3.0-2026.11.24",
            ]
            self.assertEqual(
                [sheet["title"] for sheet in cli.workbooks[token]["sheets"]],
                expected_titles,
            )
            self.assertEqual(results[0]["target_sheet_names"], expected_titles)
            self.assertEqual(cli.trash, trash_before)
            self.assertEqual(len(cli.folder_files), 1)

    def test_same_day_without_naming_plan_still_fails_on_content_mismatch(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            cli, report_path, manifest_dir, _ = self._build_world(Path(directory))
            # The historical target now uses today's planned file name and the
            # companion date contradicts the primary, so no naming plan exists.
            cli.folder_files[0]["name"] = "AR007F27尺寸表20261205"
            companion_csv = (
                report_path.parent / "items" / "AR007F27-source-workbook-companion.csv"
            )
            with companion_csv.open("w", encoding="utf-8", newline="") as handle:
                csv.writer(handle).writerows(
                    [["尺码", "S", "M", "L"], ["日期", "2026/12/01", "", ""]]
                )

            _, results = self._run_write(cli, report_path, manifest_dir)

            self.assertEqual(results[0]["status"], "failed")
            self.assertIn("worksheets", results[0]["error"])
            self.assertNotIn("Renaming existing target", results[0]["error"])
            self.assertEqual(cli.trash, [])
            self.assertEqual(len(cli.folder_files), 1)

    def test_first_row_boundary_trims_companion_and_extra_to_blank_retained_pages(
        self,
    ) -> None:
        """A companion/extra sheet whose 裁床要求 boundary is row 1 keeps one
        cleared blank row (not a zero-row sheet), verifies as an empty compact
        range, and a second run stays existing_verified."""
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            cli, report_path, manifest_dir, _ = self._build_world(root)
            chart = cli.grids[("source-workbook", "chart")]
            chart[0] = ["裁床要求"] + [""] * 7
            chart[2][0] = "边界以下旧内容"
            old_size = cli.grids[("source-workbook", "old-size")]
            old_size[0] = ["裁床要求"] + [""] * 9
            old_size[2][0] = "边界以下旧工艺"

            report = json.loads(report_path.read_text(encoding="utf-8"))
            extracted = report["items"][0]["extracted"]
            extracted["companion"].update(
                {"copy_range": "", "boundary_row": 1, "rows": []}
            )
            extracted["extra_sheets"][0].update(
                {"copy_range": "", "boundary_row": 1}
            )
            report_path.write_text(
                json.dumps(report, ensure_ascii=False), encoding="utf-8"
            )
            _write_item_csv(
                root / "items",
                cli.grids[("source-workbook", "size")][:11],
                companion_rows=[],
                style_no=self.STYLE,
                source_token="source-workbook",
                extra_rows=[[]],
            )

            _, results = self._run_write(cli, report_path, manifest_dir)
            self.assertEqual(results[0]["status"], "updated")
            new_token = results[0]["target_token"]
            sheets_by_title = {
                sheet["title"]: sheet
                for sheet in cli.workbooks[new_token]["sheets"]
            }
            chart_sheet = sheets_by_title[results[0]["companion_sheet_name"]]
            extra_sheet = sheets_by_title[
                results[0]["extra_sheets"][0]["sheet_name"]
            ]
            self.assertEqual(chart_sheet["row_count"], 1)
            self.assertEqual(extra_sheet["row_count"], 1)
            self.assertEqual(
                cli.grids[(new_token, chart_sheet["sheet_id"])],
                [[""] * chart_sheet["column_count"]],
            )
            self.assertEqual(
                cli.grids[(new_token, extra_sheet["sheet_id"])],
                [[""] * extra_sheet["column_count"]],
            )
            self.assertEqual(results[0]["companion_verified_range"], "")
            self.assertEqual(results[0]["extra_sheets"][0]["verified_range"], "")

            _, second_results = self._run_write(cli, report_path, manifest_dir)
            self.assertEqual(second_results[0]["status"], "existing_verified")
            self.assertEqual(second_results[0]["target_token"], new_token)

    def test_stale_whole_companion_target_updates_to_cropped_copy_and_prunes(self) -> None:
        """An already-synced target whose 尺码表 still holds rows below the
        source's 裁床要求 boundary fails verification and is replaced by a new
        dated copy whose companion is cropped; the old version is pruned."""
        with tempfile.TemporaryDirectory() as directory:
            cli, report_path, manifest_dir, _ = self._build_world(Path(directory))
            source_chart = cli.grids[("source-workbook", "chart")]
            source_chart[2][0] = "裁床要求"
            source_chart[3][0] = "车间要求"
            report = json.loads(report_path.read_text(encoding="utf-8"))
            report["items"][0]["extracted"]["companion"]["boundary_row"] = 3
            report_path.write_text(json.dumps(report, ensure_ascii=False), encoding="utf-8")

            # Historical target already has all three tabs, but the companion
            # was kept whole by the old behavior.
            cli.workbooks["old-target"] = {
                "revision": "3",
                "sheets": [
                    {
                        "sheet_id": "old-primary",
                        "title": self.PRIMARY_TITLE,
                        "row_count": 11,
                        "column_count": 16,
                    },
                    {
                        "sheet_id": "old-extra",
                        "title": "尺寸&工艺",
                        "row_count": 6,
                        "column_count": 10,
                    },
                    {
                        "sheet_id": "old-chart",
                        "title": "尺码表",
                        "row_count": 30,
                        "column_count": 8,
                    },
                ],
            }
            cli.grids[("old-target", "old-primary")] = [
                list(row) for row in cli.grids[("source-workbook", "size")][:11]
            ]
            cli.grids[("old-target", "old-extra")] = [
                list(row) for row in cli.grids[("source-workbook", "old-size")][:6]
            ]
            cli.grids[("old-target", "old-chart")] = [
                list(row) for row in source_chart
            ]

            _, results = self._run_write(cli, report_path, manifest_dir)
            self.assertEqual(results[0]["status"], "updated")
            new_token = results[0]["target_token"]
            self.assertNotEqual(new_token, "old-target")
            self.assertEqual(cli.trash, ["old-target"])
            self.assertEqual(
                [file["name"] for file in cli.folder_files],
                ["AR007F27尺寸表20261205"],
            )
            book = cli.workbooks[new_token]
            self.assertEqual(len(book["sheets"]), 3)
            new_chart = book["sheets"][1]
            chart_grid = cli.grids[(new_token, new_chart["sheet_id"])]
            self.assertEqual(len(chart_grid), 2)
            chart_cells = [str(cell) for row in chart_grid for cell in row]
            self.assertNotIn("裁床要求", chart_cells)
            self.assertNotIn("车间要求", chart_cells)
            self.assertEqual(chart_grid[0][:4], ["尺码", "S", "M", "L"])
            self.assertEqual(chart_grid[1][:4], ["日期", "2026/11/24", "", ""])

            _, second_results = self._run_write(cli, report_path, manifest_dir)
            self.assertEqual(second_results[0]["status"], "existing_verified")
            self.assertEqual(second_results[0]["target_token"], new_token)
            self.assertEqual(cli.trash, ["old-target"])

    def test_same_day_rename_failure_reports_rename_and_content_errors(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            cli, report_path, manifest_dir, token = (
                self._run_first_day_and_restore_legacy_titles(Path(directory))
            )
            primary_sheet = cli.workbooks[token]["sheets"][2]
            cli.grids[(token, primary_sheet["sheet_id"])][0][1] = "AR999X99"

            def broken_rename(target_token: str, sheet_id: str, title: str) -> None:
                raise TestWriteError("permission denied by tenant admin")

            cli.rename_sheet = broken_rename
            folder_before = [dict(file) for file in cli.folder_files]

            _, results = self._run_write(cli, report_path, manifest_dir)

            self.assertEqual(results[0]["status"], "failed")
            self.assertIn("permission denied by tenant admin", results[0]["error"])
            self.assertIn("content mismatch", results[0]["error"])
            self.assertIn("do not match preview CSV", results[0]["error"])
            # Nothing was renamed, overwritten, copied, or pruned.
            self.assertEqual(
                [sheet["title"] for sheet in cli.workbooks[token]["sheets"]],
                ["尺寸&工艺", "尺码表", self.PRIMARY_TITLE],
            )
            self.assertEqual(len(cli.folder_files), len(folder_before))


if __name__ == "__main__":
    unittest.main()

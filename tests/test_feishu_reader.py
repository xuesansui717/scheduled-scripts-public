from __future__ import annotations

import csv
from io import StringIO
from types import SimpleNamespace
import unittest

from size_sheet_preview.feishu_reader import FeishuReader
from size_sheet_preview.models import DriveItem, NonSizeWorkbookError


def _annotated_csv(rows: list[list[str]], start_row: int) -> str:
    buffer = StringIO()
    for offset, cells in enumerate(rows):
        buffer.write(f"[row={start_row + offset}] ")
        csv.writer(buffer).writerow(cells)
    return buffer.getvalue()


def _column_index(letters: str) -> int:
    result = 0
    for letter in letters:
        result = result * 26 + ord(letter) - 64
    return result


def config() -> SimpleNamespace:
    return SimpleNamespace(
        source=SimpleNamespace(
            root_folder_token="root",
            season_folder_tokens={},
            discover_seasons=True,
            season_name_patterns=(r"^\d{2}(?:SS|AW)$", r"^老款$"),
            allowed_categories=("童装", "男装", "女装", "老款"),
            excluded_name_patterns=(),
            accepted_file_extensions=(".xlsx", ".xlsm"),
            sheet_aliases=("尺寸&工艺", "尺码表", "尺寸表"),
            boundary_label="裁床要求",
        )
    )


class FakeCLI:
    def __init__(self) -> None:
        self.folders = {
            "root": [
                {"name": "25SS", "token": "season", "type": "folder"},
                {"name": "老款", "token": "legacy", "type": "folder"},
            ],
            "season": [{"name": "童装", "token": "kids", "type": "folder"}],
            "kids": [
                {
                    "name": "KY018跃志生产工艺单",
                    "token": "shortcut-token",
                    "type": "shortcut",
                    "url": "https://example/sheets/target-sheet",
                    "shortcut_info": {
                        "target_token": "target-sheet",
                        "target_type": "sheet",
                    },
                }
            ],
            "legacy": [
                {
                    "name": "XMS2028体操服工艺单.xlsm",
                    "token": "macro-file",
                    "type": "file",
                    "url": "https://example/file/macro-file",
                }
            ],
        }
        self.boundaries = {
            ("book", "named"): [{"value": "裁床要求"}],
            ("book", "updated"): [{"value": "裁床要求"}],
            ("book", "first"): [{"value": "裁床要求"}],
        }
        self.workbooks: dict[str, dict] = {}
        self.sheet_rows: dict[tuple[str, str], list[list[str]]] = {}
        self.cells_search_calls: list[tuple[str, str, str]] = []
        self.csv_get_calls: list[tuple[str, str, str]] = []

    def list_folder(self, token: str):
        return self.folders[token]

    def workbook_info(self, token: str):
        return self.workbooks[token]

    def cells_search(self, spreadsheet_token: str, sheet_id: str, value: str):
        self.cells_search_calls.append((spreadsheet_token, sheet_id, value))
        return {"matches": self.boundaries.get((spreadsheet_token, sheet_id), [])}

    def csv_get(self, spreadsheet_token: str, sheet_id: str, a1_range: str):
        self.csv_get_calls.append((spreadsheet_token, sheet_id, a1_range))
        rows = self.sheet_rows[(spreadsheet_token, sheet_id)]
        range_part, _, column_part = a1_range.partition(":")
        first_row = int(range_part[1:])
        last_row = int("".join(character for character in column_part if character.isdigit()))
        last_column = _column_index("".join(character for character in column_part if character.isalpha()))
        # Enforce the sheet's real width: reads must never request columns the
        # metadata-provided grid does not have (works for AA and beyond).
        sheet_width = max((len(row) for row in rows), default=0)
        if last_column > sheet_width:
            raise AssertionError(
                f"csv_get {a1_range} exceeds sheet width {sheet_width} "
                f"for ({spreadsheet_token}, {sheet_id})"
            )
        subset: list[list[str]] = []
        for row_number in range(first_row, last_row + 1):
            row = rows[row_number - 1] if row_number <= len(rows) else []
            row = list(row[:last_column])
            row.extend([""] * (last_column - len(row)))
            subset.append(row)
        return {
            "annotated_csv": _annotated_csv(subset, first_row),
            "revision": "12",
        }


def _ar007_workbook_cli() -> FakeCLI:
    """Mirror AR007F27--YZ生产工艺单-2026-8-3: 下单表 / 退改更新尺寸表 / 尺码表 / 大货BOM."""
    cli = FakeCLI()
    cli.workbooks["ar007"] = {
        "revision": "41",
        "sheets": [
            {"sheet_id": "order", "title": "下单表", "row_count": 10, "column_count": 5, "index": 0},
            {
                "sheet_id": "size",
                "title": "2026-11-24退改更新尺寸表",
                "row_count": 40,
                "column_count": 16,
                "index": 1,
            },
            {"sheet_id": "chart", "title": "尺码表", "row_count": 30, "column_count": 8, "index": 2},
            {"sheet_id": "bom", "title": "大货BOM", "row_count": 50, "column_count": 9, "index": 3},
        ],
    }
    size = [[""] * 16 for _ in range(40)]
    size[0][0] = "款号"
    size[0][1] = "AR007F27"
    size[10][15] = "注意"
    size[11][0] = "裁床要求"
    cli.sheet_rows[("ar007", "size")] = size
    chart = [[""] * 8 for _ in range(30)]
    chart[0] = ["尺码", "S", "M", "L", "", "", "", ""]
    chart[1] = ["胸围", "90", "94", "98", "", "", "", ""]
    chart[2][0] = "裁床要求"
    chart[3][0] = "车间要求"
    chart[4][0] = "包装要求"
    cli.sheet_rows[("ar007", "chart")] = chart
    cli.boundaries[("ar007", "size")] = [{"value": "裁床要求"}]
    cli.boundaries[("ar007", "chart")] = [{"value": "裁床要求"}]
    return cli


def _online_item(token: str = "ar007") -> DriveItem:
    return DriveItem(
        token=token,
        name="AR007F27--YZ生产工艺单-2026-8-3",
        item_type="sheet",
        url="https://example/sheets/ar007",
        parent_token="kids",
        path="27SS/童装/AR007F27--YZ生产工艺单-2026-8-3",
        season="27SS",
        category="童装",
    )


class FeishuReaderTests(unittest.TestCase):
    def test_inventory_discovers_seasons_resolves_shortcuts_and_accepts_xlsm(self) -> None:
        reader = FeishuReader(config(), FakeCLI())
        inventory, excluded = reader.inventory()
        self.assertEqual(excluded, [])
        by_token = {item.token: item for item in inventory}
        self.assertEqual(by_token["target-sheet"].item_type, "sheet")
        self.assertEqual(by_token["target-sheet"].season, "25SS")
        self.assertEqual(by_token["target-sheet"].category, "童装")
        self.assertEqual(by_token["macro-file"].season, "老款")
        self.assertEqual(by_token["macro-file"].category, "老款")

    def test_dimensions_title_has_priority_over_other_boundary_sheet(self) -> None:
        reader = FeishuReader(config(), FakeCLI())
        selected = reader._find_size_sheet(
            "book",
            [
                {
                    "sheet_id": "updated",
                    "sheet_name": "2026年7月更新工艺说明",
                    "row_count": 80,
                    "column_count": 20,
                },
                {
                    "sheet_id": "named",
                    "sheet_name": "2025年12月尺寸表",
                    "row_count": 40,
                    "column_count": 20,
                },
            ],
        )
        self.assertEqual(selected.sheet_id, "named")

    def test_boundary_fallback_prefers_update_over_first_order(self) -> None:
        reader = FeishuReader(config(), FakeCLI())
        selected = reader._find_size_sheet(
            "book",
            [
                {
                    "sheet_id": "first",
                    "sheet_name": "首单尺码表",
                    "row_count": 50,
                    "column_count": 20,
                },
                {
                    "sheet_id": "updated",
                    "sheet_name": "2026-05-12退改更新尺码表",
                    "row_count": 60,
                    "column_count": 20,
                },
            ],
        )
        self.assertEqual(selected.sheet_id, "updated")

    def test_returned_revision_beats_reference_copy(self) -> None:
        reader = FeishuReader(config(), FakeCLI())
        selected = reader._find_size_sheet(
            "book",
            [
                {
                    "sheet_id": "updated",
                    "sheet_name": "退改后尺寸&工艺",
                    "row_count": 60,
                    "column_count": 20,
                },
                {
                    "sheet_id": "first",
                    "sheet_name": "退改前尺寸表--资料保留，无需参考",
                    "row_count": 60,
                    "column_count": 20,
                },
            ],
        )
        self.assertEqual(selected.sheet_id, "updated")


class OnlineTiedSizeSheetTests(unittest.TestCase):
    def _tie_cli(self) -> FakeCLI:
        cli = FakeCLI()
        cli.workbooks["tie"] = {
            "revision": "7",
            "sheets": [
                {"sheet_id": "chart", "title": "尺码表", "row_count": 6, "column_count": 3, "index": 0},
                {"sheet_id": "w003", "title": "W003", "row_count": 6, "column_count": 3, "index": 1},
                {"sheet_id": "w007", "title": "W007", "row_count": 6, "column_count": 3, "index": 2},
                {"sheet_id": "w010", "title": "W010", "row_count": 6, "column_count": 3, "index": 3},
            ],
        }
        rows = {
            "chart": [["款号", "YSS628", ""], ["尺码", "S", "M"], ["胸围", "90", "94"]],
            "w003": [["款号", "W003", ""], ["尺码", "XS", ""]],
            "w007": [["款号", "W007", ""], ["尺码", "S", ""]],
            "w010": [["说明", "尺码表（YSW418）", ""], ["尺码", "L", ""]],
        }
        for sheet_id, content in rows.items():
            grid = [list(row) for row in content] + [[""] * 3 for _ in range(6 - len(content))]
            grid[5][0] = "裁床要求"
            grid.append([""] * 3)
            grid = grid[:6]
            cli.sheet_rows[("tie", sheet_id)] = grid
            cli.boundaries[("tie", sheet_id)] = [{"value": "裁床要求"}]
        return cli

    def _item(self, name: str = "YSS628.xlsx") -> DriveItem:
        return DriveItem(
            token="tie",
            name=name,
            item_type="sheet",
            url="https://example/sheets/tie",
            parent_token="kids",
            path=f"27SS/童装/{name}",
            season="27SS",
            category="童装",
        )

    def test_tied_size_pages_use_explicit_style_field_and_drop_other_style_tabs(self) -> None:
        cli = self._tie_cli()
        reader = FeishuReader(config(), cli)
        extracted = reader.extract(self._item())
        assert extracted is not None
        self.assertEqual(extracted.alias, "尺码表")
        self.assertEqual(extracted.style_no, "YSS628")
        self.assertEqual(extracted.copy_range, "A1:C5")
        self.assertIsNone(extracted.companion)
        self.assertEqual(extracted.extra_sheets, [])

    def test_tied_size_pages_without_matching_style_field_fail_for_review(self) -> None:
        cli = self._tie_cli()
        reader = FeishuReader(config(), cli)
        with self.assertRaisesRegex(ValueError, "Multiple equally preferred"):
            reader.extract(self._item("YSS506.xlsx"))

    def test_tie_selecting_other_title_keeps_cropped_size_chart_companion(self) -> None:
        cli = FakeCLI()
        cli.workbooks["tie"] = {
            "revision": "8",
            "sheets": [
                {"sheet_id": "chart", "title": "尺码表", "row_count": 6, "column_count": 3, "index": 0},
                {"sheet_id": "size", "title": "尺寸表", "row_count": 6, "column_count": 3, "index": 1},
            ],
        }
        chart = [["款号", "OTHER", ""], ["尺码", "S", "M"], ["", "", ""], ["裁床要求", "", ""], ["", "", ""], ["", "", ""]]
        size = [["款号", "YSS628", ""], ["尺码", "M", ""], ["", "", ""], ["裁床要求", "", ""], ["", "", ""], ["", "", ""]]
        cli.sheet_rows[("tie", "chart")] = chart
        cli.sheet_rows[("tie", "size")] = size
        cli.boundaries[("tie", "chart")] = [{"value": "裁床要求"}]
        cli.boundaries[("tie", "size")] = [{"value": "裁床要求"}]
        reader = FeishuReader(config(), cli)
        extracted = reader.extract(self._item())
        self.assertEqual(extracted.alias, "尺寸表")
        assert extracted.companion is not None
        self.assertEqual(extracted.companion.title, "尺码表")
        self.assertEqual(extracted.companion.boundary_row, 4)
        self.assertEqual(extracted.companion.copy_range, "A1:C2")
        self.assertEqual(
            extracted.companion.rows,
            [["款号", "OTHER", ""], ["尺码", "S", "M"]],
        )


class OnlineNonSizeWorkbookTests(unittest.TestCase):
    def _workbook_cli(self, sheets: list[dict], boundaries: dict[str, list[dict]]) -> FakeCLI:
        cli = FakeCLI()
        cli.workbooks["non-size"] = {"revision": "3", "sheets": sheets}
        for sheet in sheets:
            rows = [[""] * 4 for _ in range(4)]
            rows[0][0] = "加色资料"
            cli.sheet_rows[("non-size", sheet["sheet_id"])] = rows
            cli.boundaries[("non-size", sheet["sheet_id"])] = boundaries.get(
                sheet["sheet_id"], []
            )
        return cli

    def _item(self) -> DriveItem:
        return DriveItem(
            token="non-size",
            name="老款/AL002--加色生成资料2026.11.30.xlsx",
            item_type="sheet",
            url="https://example/sheets/non-size",
            parent_token="kids",
            path="老款/AL002--加色生成资料2026.11.30.xlsx",
            season="老款",
            category="老款",
        )

    def test_non_size_workbook_without_boundary_is_skipped(self) -> None:
        cli = self._workbook_cli(
            [
                {"sheet_id": "bom", "title": "BOM资料", "row_count": 4, "column_count": 4, "index": 0},
                {"sheet_id": "color", "title": "花稿情况", "row_count": 4, "column_count": 4, "index": 1},
            ],
            {},
        )
        reader = FeishuReader(config(), cli)
        with self.assertRaises(NonSizeWorkbookError) as caught:
            reader.extract(self._item())
        self.assertEqual(
            str(caught.exception),
            "非尺寸工艺单：未找到裁床要求边界，且无尺寸/尺码页签",
        )

    def test_size_titled_workbook_without_boundary_is_still_an_exception(self) -> None:
        cli = self._workbook_cli(
            [
                {"sheet_id": "grading", "title": "跳码尺码表", "row_count": 4, "column_count": 4, "index": 0},
            ],
            {},
        )
        reader = FeishuReader(config(), cli)
        with self.assertRaises(ValueError) as caught:
            reader.extract(self._item())
        self.assertNotIsInstance(caught.exception, NonSizeWorkbookError)
        self.assertIn("do not contain boundary label", str(caught.exception))


class OnlineCompanionSheetTests(unittest.TestCase):
    def test_online_extract_keeps_exact_size_chart_companion_discovered_from_metadata(self) -> None:
        cli = _ar007_workbook_cli()
        reader = FeishuReader(config(), cli)
        extracted = reader.extract(_online_item())
        self.assertEqual(extracted.alias, "2026-11-24退改更新尺寸表")
        self.assertEqual(extracted.boundary_row, 12)
        self.assertEqual(extracted.copy_range, "A1:P11")
        companion = extracted.companion
        self.assertIsNotNone(companion)
        self.assertEqual(companion.title, "尺码表")
        self.assertEqual(companion.boundary_row, 3)
        self.assertEqual(companion.copy_range, "A1:D2")
        self.assertEqual(
            companion.rows,
            [["尺码", "S", "M", "L"], ["胸围", "90", "94", "98"]],
        )
        self.assertTrue(companion.content_hash)
        # Boundary lookup happened on the primary and companion sheets only;
        # unrelated tabs were never queried with extra API calls.
        self.assertEqual(
            cli.cells_search_calls,
            [("ar007", "size", "裁床要求")],
        )
        queried = {(token, sheet_id) for token, sheet_id, _ in cli.csv_get_calls}
        self.assertIn(("ar007", "chart"), queried)
        self.assertNotIn(("ar007", "order"), queried)
        self.assertNotIn(("ar007", "bom"), queried)

    def test_companion_reads_are_chunked_and_capped_at_used_rows(self) -> None:
        cli = _ar007_workbook_cli()
        chart = cli.sheet_rows[("ar007", "chart")]
        chart[2][0] = ""
        chart[3][0] = ""
        chart[4][0] = ""
        chart.extend([[""] * 8 for _ in range(70)])
        chart[94][3] = "XXL"
        chart[95][0] = "裁床要求"
        chart[96][0] = "车间要求"
        cli.workbooks["ar007"]["sheets"][2]["row_count"] = 100
        reader = FeishuReader(config(), cli)
        extracted = reader.extract(_online_item())
        chart_calls = [range_value for _, sheet_id, range_value in cli.csv_get_calls if sheet_id == "chart"]
        self.assertEqual(chart_calls, ["A1:H80", "A81:H100"])
        assert extracted.companion is not None
        self.assertEqual(extracted.companion.boundary_row, 96)
        self.assertEqual(extracted.companion.copy_range, "A1:D95")
        self.assertEqual(len(extracted.companion.rows), 95)
        self.assertEqual(extracted.companion.rows[94][3], "XXL")

    def test_primary_named_size_chart_tab_has_no_separate_companion(self) -> None:
        cli = FakeCLI()
        cli.workbooks["book"] = {
            "revision": "2",
            "sheets": [
                {"sheet_id": "order", "title": "下单表", "row_count": 10, "column_count": 5, "index": 0},
                {"sheet_id": "chart", "title": "尺码表", "row_count": 30, "column_count": 8, "index": 1},
                {"sheet_id": "bom", "title": "大货BOM", "row_count": 20, "column_count": 6, "index": 2},
            ],
        }
        chart = [[""] * 8 for _ in range(30)]
        chart[0][0] = "款号"
        chart[5][0] = "裁床要求"
        cli.sheet_rows[("book", "chart")] = chart
        cli.boundaries[("book", "chart")] = [{"value": "裁床要求"}]
        reader = FeishuReader(config(), cli)
        extracted = reader.extract(_online_item("book"))
        self.assertEqual(extracted.alias, "尺码表")
        self.assertIsNone(extracted.companion)

    def test_multiple_exact_size_chart_tabs_fail_safely_for_review(self) -> None:
        cli = _ar007_workbook_cli()
        cli.workbooks["ar007"]["sheets"].append(
            {"sheet_id": "chart-two", "title": "尺码表 ", "row_count": 5, "column_count": 4, "index": 4}
        )
        cli.sheet_rows[("ar007", "chart-two")] = [[""] * 4 for _ in range(5)]
        reader = FeishuReader(config(), cli)
        # Normalized duplicate candidates are ambiguous; extraction fails for
        # review instead of discarding both while claiming success.
        with self.assertRaisesRegex(ValueError, "尺码表"):
            reader.extract(_online_item())
        queried = {sheet_id for _, sheet_id, _ in cli.csv_get_calls}
        self.assertNotIn("chart-two", queried)

    def test_blank_size_chart_tab_without_boundary_is_kept_whole(self) -> None:
        """A blank exact 尺码表 companion has no cells below a boundary to
        leak, so the original whole-tab rule applies: it is kept with its
        formatting/image totals instead of failing for review."""
        cli = _ar007_workbook_cli()
        cli.sheet_rows[("ar007", "chart")] = [[""] * 8 for _ in range(30)]
        cli.boundaries[("ar007", "chart")] = []
        cli.workbooks["ar007"]["sheets"][2]["merged_cells_count"] = 2
        cli.workbooks["ar007"]["sheets"][2]["float_image_count"] = 3
        reader = FeishuReader(config(), cli)
        extracted = reader.extract(_online_item())
        companion = extracted.companion
        self.assertIsNotNone(companion)
        assert companion is not None
        self.assertEqual(companion.title, "尺码表")
        self.assertIsNone(companion.boundary_row)
        self.assertEqual(companion.copy_range, "")
        self.assertEqual(companion.rows, [])
        self.assertEqual(companion.merged_cells_count, 2)
        self.assertEqual(companion.image_count, 3)

    def test_nonblank_size_chart_tab_without_boundary_fails_closed(self) -> None:
        """Only a genuinely blank companion keeps the whole-tab rule. Content
        without a 裁床要求 boundary can still leak below a boundary, so it
        fails closed for review."""
        cli = _ar007_workbook_cli()
        chart = [[""] * 8 for _ in range(30)]
        chart[0] = ["尺码", "S", "M", "L", "", "", "", ""]
        chart[1] = ["胸围", "90", "94", "98", "", "", "", ""]
        cli.sheet_rows[("ar007", "chart")] = chart
        cli.boundaries[("ar007", "chart")] = []
        reader = FeishuReader(config(), cli)
        with self.assertRaisesRegex(
            ValueError, "Companion sheet.*missing from the compact grid read"
        ):
            reader.extract(_online_item())

    def test_blank_companion_with_boundary_on_first_row_is_kept_empty(self) -> None:
        cli = _ar007_workbook_cli()
        chart = [[""] * 8 for _ in range(30)]
        chart[0][0] = "裁床要求"
        cli.sheet_rows[("ar007", "chart")] = chart
        reader = FeishuReader(config(), cli)
        extracted = reader.extract(_online_item())
        companion = extracted.companion
        self.assertIsNotNone(companion)
        assert companion is not None
        self.assertEqual(companion.title, "尺码表")
        self.assertEqual(companion.boundary_row, 1)
        self.assertEqual(companion.copy_range, "")
        self.assertEqual(companion.rows, [])

    def test_companion_with_incomplete_metadata_fails_closed(self) -> None:
        """A raw-title match must never silently fall back to single-tab
        behavior when Feishu returns incomplete metadata: blank tabs still
        carry positive grid counts, so anything else is a fail-closed error."""
        for broken_meta in (
            {"sheet_id": "chart", "title": "尺码表", "row_count": 0, "column_count": 8, "index": 2},
            {"sheet_id": "chart", "title": "尺码表", "row_count": 30, "column_count": 0, "index": 2},
            {"title": "尺码表", "row_count": 30, "column_count": 8, "index": 2},
        ):
            cli = _ar007_workbook_cli()
            cli.workbooks["ar007"]["sheets"][2] = broken_meta
            reader = FeishuReader(config(), cli)
            with self.assertRaisesRegex(ValueError, "incomplete workbook metadata"):
                reader.extract(_online_item())
            queried = {sheet_id for _, sheet_id, _ in cli.csv_get_calls}
            self.assertNotIn("chart", queried)

    def test_companion_missing_annotated_csv_string_fails_closed(self) -> None:
        """A blank companion is accepted only when the payload explicitly
        carries an annotated_csv string and no has_more flag."""
        cli = _ar007_workbook_cli()
        original_csv_get = cli.csv_get

        def drop_csv(token: str, sheet_id: str, a1_range: str):
            data = original_csv_get(token, sheet_id, a1_range)
            if sheet_id == "chart":
                data.pop("annotated_csv")
            return data

        cli.csv_get = drop_csv  # type: ignore[method-assign]
        reader = FeishuReader(config(), cli)
        with self.assertRaisesRegex(ValueError, "annotated_csv"):
            reader.extract(_online_item())

    def test_companion_nonempty_payload_without_rows_fails_closed(self) -> None:
        """A non-empty malformed payload must not be mistaken for a blank
        companion; otherwise the identified tab could be pruned as empty."""
        cli = _ar007_workbook_cli()
        original_csv_get = cli.csv_get

        def corrupt_chart(token: str, sheet_id: str, a1_range: str):
            data = original_csv_get(token, sheet_id, a1_range)
            if sheet_id == "chart":
                data["annotated_csv"] = "error: invalid range"
            return data

        cli.csv_get = corrupt_chart  # type: ignore[method-assign]
        reader = FeishuReader(config(), cli)
        with self.assertRaisesRegex(ValueError, "without any parsable row records"):
            reader.extract(_online_item())

    def test_companion_truncated_response_fails_closed(self) -> None:
        cli = _ar007_workbook_cli()
        original_csv_get = cli.csv_get

        def truncate_chart(token: str, sheet_id: str, a1_range: str):
            data = original_csv_get(token, sheet_id, a1_range)
            if sheet_id == "chart":
                data["has_more"] = True
            return data

        cli.csv_get = truncate_chart  # type: ignore[method-assign]
        reader = FeishuReader(config(), cli)
        with self.assertRaisesRegex(ValueError, "truncated"):
            reader.extract(_online_item())

    def test_companion_grid_beyond_column_z_is_read_to_aa(self) -> None:
        """A companion wider than Z must be requested and parsed through the
        AA column; the range-aware fake enforces the sheet's real width."""
        cli = _ar007_workbook_cli()
        cli.workbooks["ar007"]["sheets"][2] = {
            "sheet_id": "chart",
            "title": "尺码表",
            "row_count": 30,
            "column_count": 27,
            "index": 2,
        }
        chart = [[""] * 27 for _ in range(30)]
        chart[0] = ["尺码"] + [""] * 25 + ["XXL"]
        chart[1] = ["胸围", "90", "94", "98"]
        chart[2][0] = "裁床要求"
        cli.sheet_rows[("ar007", "chart")] = chart
        reader = FeishuReader(config(), cli)
        extracted = reader.extract(_online_item())
        assert extracted.companion is not None
        self.assertEqual(extracted.companion.copy_range, "A1:AA2")
        self.assertEqual(extracted.companion.rows[0][26], "XXL")
        self.assertEqual(
            extracted.companion.rows[1], ["胸围", "90", "94", "98"] + [""] * 23
        )
        chart_calls = [
            range_value for _, sheet_id, range_value in cli.csv_get_calls if sheet_id == "chart"
        ]
        self.assertEqual(chart_calls, ["A1:AA30"])


def _ar0024_workbook_cli() -> FakeCLI:
    """Mirror AR0024S27: 下单表 / 尺寸&工艺(退改前) / 2026-12-01退改更新尺寸表 / 尺码表 / 大货BOM.

    Both size pages hold a 裁床要求 boundary, so the workbook keeps two size
    tabs: the 退改更新 page as primary and the pre-revision 尺寸&工艺 page as
    an extra retained in full."""
    cli = FakeCLI()
    cli.workbooks["ar0024"] = {
        "revision": "17",
        "sheets": [
            {"sheet_id": "order", "title": "下单表", "row_count": 10, "column_count": 5, "index": 0},
            {"sheet_id": "old-size", "title": "尺寸&工艺", "row_count": 20, "column_count": 10, "index": 1},
            {
                "sheet_id": "new-size",
                "title": "2026-12-01退改更新尺寸表",
                "row_count": 40,
                "column_count": 16,
                "index": 2,
            },
            {"sheet_id": "chart", "title": "尺码表", "row_count": 30, "column_count": 8, "index": 3},
            {"sheet_id": "bom", "title": "大货BOM", "row_count": 50, "column_count": 9, "index": 4},
        ],
    }
    old_size = [[""] * 10 for _ in range(20)]
    old_size[0][0] = "款号"
    old_size[0][1] = "AR0024S27"
    old_size[6][0] = "裁床要求"
    old_size[10][1] = "以下为退改前工艺，仅作留档"
    cli.sheet_rows[("ar0024", "old-size")] = old_size
    new_size = [[""] * 16 for _ in range(40)]
    new_size[0][0] = "款号"
    new_size[0][1] = "AR0024S27"
    new_size[11][0] = "裁床要求"
    cli.sheet_rows[("ar0024", "new-size")] = new_size
    chart = [[""] * 8 for _ in range(30)]
    chart[0] = ["尺码", "S", "M", "L", "", "", "", ""]
    chart[1] = ["胸围", "90", "94", "98", "", "", "", ""]
    chart[2][0] = "裁床要求"
    cli.sheet_rows[("ar0024", "chart")] = chart
    cli.boundaries[("ar0024", "old-size")] = [{"value": "裁床要求"}]
    cli.boundaries[("ar0024", "new-size")] = [{"value": "裁床要求"}]
    cli.boundaries[("ar0024", "chart")] = [{"value": "裁床要求"}]
    return cli


def _ar0024_item() -> DriveItem:
    return DriveItem(
        token="ar0024",
        name="AR0024S27--YZ生产工艺单-2026-12-1",
        item_type="sheet",
        url="https://example/sheets/ar0024",
        parent_token="kids",
        path="27SS/童装/AR0024S27--YZ生产工艺单-2026-12-1",
        season="27SS",
        category="童装",
    )


def _append_sheet(cli: FakeCLI, token: str, meta: dict, rows: list[list[str]], boundary: bool) -> None:
    cli.workbooks[token]["sheets"].append(meta)
    cli.sheet_rows[(token, str(meta.get("sheet_id", "")))] = rows
    if boundary:
        cli.boundaries[(token, meta["sheet_id"])] = [{"value": "裁床要求"}]


class OnlineExtraSizeSheetTests(unittest.TestCase):
    def test_pre_revision_size_page_is_cropped_at_its_own_boundary_as_extra_sheet(self) -> None:
        """AR0024S27 shape: the 退改更新 page wins as primary while the
        pre-revision 尺寸&工艺 page is kept as an extra tab cropped at its own
        裁床要求 boundary, exactly like the primary tab. Everything at and
        below the boundary row (including the retained-for-reference notes) is
        dropped."""
        cli = _ar0024_workbook_cli()
        reader = FeishuReader(config(), cli)
        extracted = reader.extract(_ar0024_item())
        self.assertEqual(extracted.alias, "2026-12-01退改更新尺寸表")
        self.assertEqual(extracted.boundary_row, 12)
        self.assertEqual(len(extracted.extra_sheets), 1)
        extra = extracted.extra_sheets[0]
        self.assertEqual(extra.title, "尺寸&工艺")
        self.assertEqual(extra.boundary_row, 7)
        # Only row 1 carries content above the boundary; rows 7-11 (boundary
        # and the pre-revision notes below it) are excluded.
        self.assertEqual(extra.copy_range, "A1:B1")
        self.assertEqual(extra.rows, [["款号", "AR0024S27"]])
        self.assertEqual(extra.image_count, 0)
        self.assertEqual(extra.merged_cells_count, 0)
        queried = {(token, sheet_id) for token, sheet_id, _ in cli.csv_get_calls}
        self.assertIn(("ar0024", "old-size"), queried)
        self.assertNotIn(("ar0024", "order"), queried)
        self.assertNotIn(("ar0024", "bom"), queried)
        self.assertIn(("ar0024", "chart"), queried)
        searched = {(token, sheet_id) for token, sheet_id, _ in cli.cells_search_calls}
        self.assertNotIn(("ar0024", "chart"), searched)
        self.assertNotIn(("ar0024", "bom"), searched)

    def test_extra_sheet_crop_keeps_rows_above_boundary_and_blank_rows(self) -> None:
        """Rows between the last content and the boundary stay as blank rows in
        the compact snapshot, and the boundary row itself is excluded."""
        cli = _ar0024_workbook_cli()
        old_size = cli.sheet_rows[("ar0024", "old-size")]
        old_size[4][1] = "样衣说明"
        reader = FeishuReader(config(), cli)
        extracted = reader.extract(_ar0024_item())
        extra = extracted.extra_sheets[0]
        self.assertEqual(extra.boundary_row, 7)
        self.assertEqual(extra.copy_range, "A1:B5")
        self.assertEqual(len(extra.rows), 5)
        self.assertEqual(extra.rows[4], ["", "样衣说明"])
        self.assertNotIn("A7", extra.rows)

    def test_extra_sheet_boundary_on_first_row_yields_empty_crop(self) -> None:
        """A size tab whose very first row is the boundary has nothing above
        it; the retained tab stays blank rather than failing closed."""
        cli = _ar0024_workbook_cli()
        old_size = cli.sheet_rows[("ar0024", "old-size")]
        old_size[0] = ["裁床要求"]
        old_size[6] = [""] * 10
        reader = FeishuReader(config(), cli)
        extracted = reader.extract(_ar0024_item())
        extra = extracted.extra_sheets[0]
        self.assertEqual(extra.boundary_row, 1)
        self.assertEqual(extra.copy_range, "")
        self.assertEqual(extra.rows, [])

    def test_extra_crop_stops_reading_after_boundary_chunk(self) -> None:
        """Once the boundary is found there is no reason to read rows below it;
        the extra tab keeps only the chunks up to the boundary."""
        cli = _ar0024_workbook_cli()
        cli.workbooks["ar0024"]["sheets"][1]["row_count"] = 100
        old_size = cli.sheet_rows[("ar0024", "old-size")]
        old_size.extend([[""] * 10 for _ in range(80)])
        reader = FeishuReader(config(), cli)
        reader.extract(_ar0024_item())
        old_size_ranges = [
            range_value
            for _, sheet_id, range_value in cli.csv_get_calls
            if sheet_id == "old-size"
        ]
        self.assertEqual(old_size_ranges, ["A1:J80"])

    def test_boundary_lookup_is_cached_between_primary_and_extra_reads(self) -> None:
        cli = _ar0024_workbook_cli()
        reader = FeishuReader(config(), cli)
        reader.extract(_ar0024_item())
        searches = [(sheet_id, value) for _, sheet_id, value in cli.cells_search_calls]
        self.assertEqual(
            searches,
            [
                ("old-size", "裁床要求"),
                ("new-size", "裁床要求"),
            ],
        )

    def test_size_titled_tab_without_boundary_fails_closed(self) -> None:
        """A page named like a size tab but without a 裁床要求 row is not
        silently deleted as an old size page: extraction fails for review,
        and the tab is never full-read."""
        cli = _ar007_workbook_cli()
        _append_sheet(
            cli,
            "ar007",
            {"sheet_id": "legacy-size", "title": "旧尺寸页", "row_count": 10, "column_count": 6, "index": 4},
            [[""] * 6 for _ in range(10)],
            boundary=False,
        )
        reader = FeishuReader(config(), cli)
        with self.assertRaisesRegex(ValueError, "旧尺寸页.*do not contain boundary label"):
            reader.extract(_online_item())
        queried = {sheet_id for _, sheet_id, _ in cli.csv_get_calls}
        self.assertNotIn("legacy-size", queried)

    def test_extra_tab_with_incomplete_metadata_fails_closed(self) -> None:
        """A size-titled tab whose workbook metadata is unusable must fail
        closed instead of silently falling out of the retained set."""
        for broken_meta in (
            {"sheet_id": "legacy-size", "title": "旧尺寸页", "row_count": 0, "column_count": 6, "index": 4},
            {"sheet_id": "", "title": "旧尺寸页", "row_count": 10, "column_count": 6, "index": 4},
            {"title": "旧尺寸页", "row_count": 10, "column_count": 6, "index": 4},
        ):
            cli = _ar007_workbook_cli()
            _append_sheet(cli, "ar007", broken_meta, [[""] * 6 for _ in range(10)], boundary=False)
            reader = FeishuReader(config(), cli)
            with self.assertRaisesRegex(ValueError, "incomplete workbook metadata"):
                reader.extract(_online_item())
            queried = {sheet_id for _, sheet_id, _ in cli.csv_get_calls}
            self.assertNotIn("legacy-size", queried)

    def test_extra_tab_boundary_missing_from_grid_read_fails_closed(self) -> None:
        """A tab qualified by a boundary cell search must show that boundary
        in the compact grid read; anything else is a read inconsistency."""
        cli = _ar007_workbook_cli()
        _append_sheet(
            cli,
            "ar007",
            {"sheet_id": "legacy-size", "title": "旧尺寸页", "row_count": 10, "column_count": 6, "index": 4},
            [[""] * 6 for _ in range(10)],
            boundary=True,
        )
        reader = FeishuReader(config(), cli)
        with self.assertRaisesRegex(ValueError, "missing from the compact grid read"):
            reader.extract(_online_item())

    def test_exact_size_chart_with_boundary_stays_companion_not_extra(self) -> None:
        """An exact 尺码表 tab keeps its own companion rule even when it holds
        a boundary row; it is never claimed as an extra size tab."""
        cli = _ar007_workbook_cli()
        chart = cli.sheet_rows[("ar007", "chart")]
        chart[5][0] = "裁床要求"
        cli.boundaries[("ar007", "chart")] = [{"value": "裁床要求"}]
        reader = FeishuReader(config(), cli)
        extracted = reader.extract(_online_item())
        self.assertIsNotNone(extracted.companion)
        assert extracted.companion is not None
        self.assertEqual(extracted.companion.title, "尺码表")
        self.assertEqual(extracted.companion.boundary_row, 3)
        self.assertEqual(extracted.extra_sheets, [])
        searched = {sheet_id for _, sheet_id, _ in cli.cells_search_calls}
        self.assertNotIn("chart", searched)
        queried = {sheet_id for _, sheet_id, _ in cli.csv_get_calls}
        self.assertIn("chart", queried)

    def test_duplicate_extra_titles_fail_for_review(self) -> None:
        """Two retained tabs with the same normalized title cannot both be
        written to the target workbook; extraction fails for review."""
        cli = _ar007_workbook_cli()
        _append_sheet(
            cli,
            "ar007",
            {"sheet_id": "first-chart", "title": "首单尺码表", "row_count": 10, "column_count": 6, "index": 4},
            [["" for _ in range(6)] for _ in range(10)],
            boundary=True,
        )
        rows = [[""] * 6 for _ in range(10)]
        rows[0][0] = "裁床要求"
        _append_sheet(
            cli,
            "ar007",
            {"sheet_id": "first-chart-two", "title": "首单尺码表 ", "row_count": 10, "column_count": 6, "index": 5},
            rows,
            boundary=True,
        )
        reader = FeishuReader(config(), cli)
        with self.assertRaisesRegex(ValueError, "share the normalized title"):
            reader.extract(_online_item())


class ScanItemReportTests(unittest.TestCase):
    def test_scan_item_dict_drops_companion_rows_but_keeps_verification_metadata(self) -> None:
        cli = _ar007_workbook_cli()
        reader = FeishuReader(config(), cli)
        extracted = reader.extract(_online_item())
        from size_sheet_preview.models import ScanItem

        payload = ScanItem(
            source=_online_item(),
            action="无变化",
            status="pending_review",
            extracted=extracted,
        ).to_dict()
        companion_payload = payload["extracted"]["companion"]
        self.assertNotIn("rows", companion_payload)
        self.assertEqual(companion_payload["title"], "尺码表")
        self.assertEqual(companion_payload["copy_range"], "A1:D2")
        self.assertEqual(companion_payload["image_count"], 0)
        self.assertTrue(companion_payload["content_hash"])

    def test_scan_item_dict_drops_extra_sheet_rows_but_keeps_metadata(self) -> None:
        cli = _ar0024_workbook_cli()
        reader = FeishuReader(config(), cli)
        extracted = reader.extract(_ar0024_item())
        from size_sheet_preview.models import ScanItem

        payload = ScanItem(
            source=_ar0024_item(),
            action="无变化",
            status="pending_review",
            extracted=extracted,
        ).to_dict()
        extra_payloads = payload["extracted"]["extra_sheets"]
        self.assertEqual(len(extra_payloads), 1)
        self.assertNotIn("rows", extra_payloads[0])
        self.assertEqual(extra_payloads[0]["title"], "尺寸&工艺")
        self.assertEqual(extra_payloads[0]["copy_range"], "A1:B1")
        self.assertEqual(extra_payloads[0]["boundary_row"], 7)
        self.assertTrue(extra_payloads[0]["content_hash"])
        # A workbook with no extra tabs serializes an empty list so previews
        # written before this change stay structurally comparable.
        plain = FeishuReader(config(), _ar007_workbook_cli()).extract(_online_item())
        plain_payload = ScanItem(
            source=_online_item(), action="无变化", status="pending_review", extracted=plain
        ).to_dict()
        self.assertEqual(plain_payload["extracted"]["extra_sheets"], [])


if __name__ == "__main__":
    unittest.main()

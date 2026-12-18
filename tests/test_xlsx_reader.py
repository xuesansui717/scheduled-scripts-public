from __future__ import annotations

from pathlib import Path
import tempfile
import unittest
import zipfile
from xml.sax.saxutils import escape

from size_sheet_preview.models import NonSizeWorkbookError
from size_sheet_preview.xlsx_reader import read_xlsx_size_sheet


def write_workbook(path: Path, sheets: list[tuple[str, list[tuple[int, list[str]]]]]) -> None:
    workbook_sheets = []
    relationships = []
    worksheet_xml: list[tuple[str, str]] = []
    for index, (title, rows) in enumerate(sheets, start=1):
        workbook_sheets.append(
            f'<sheet name="{escape(title)}" sheetId="{index}" r:id="rId{index}"/>'
        )
        relationships.append(
            f'<Relationship Id="rId{index}" Target="worksheets/sheet{index}.xml"/>'
        )
        row_xml = []
        for row_number, cells in rows:
            cell_xml = []
            for column_index, value in enumerate(cells):
                column = chr(65 + column_index)
                cell_xml.append(
                    f'<c r="{column}{row_number}" t="inlineStr"><is><t>{escape(value)}</t></is></c>'
                )
            row_xml.append(f'<row r="{row_number}">{"".join(cell_xml)}</row>')
        worksheet_xml.append(
            (
                f"xl/worksheets/sheet{index}.xml",
                '<?xml version="1.0"?><worksheet '
                'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                f'<sheetData>{"".join(row_xml)}</sheetData></worksheet>',
            )
        )
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr(
            "xl/workbook.xml",
            '<?xml version="1.0"?><workbook '
            'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f'<sheets>{"".join(workbook_sheets)}</sheets></workbook>',
        )
        archive.writestr(
            "xl/_rels/workbook.xml.rels",
            '<?xml version="1.0"?><Relationships '
            'xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'{"".join(relationships)}</Relationships>',
        )
        for name, value in worksheet_xml:
            archive.writestr(name, value)


class XlsxReaderTests(unittest.TestCase):
    def test_non_size_workbook_without_boundary_is_skipped(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "AL002--加色生成资料2026.11.30.xlsx"
            write_workbook(
                path,
                [
                    ("Sheet1", [(1, ["色卡", "BOM"]), (2, ["面料", "棉"])]),
                    ("花稿情况", [(1, ["花稿", "备注"])]),
                ],
            )
            with self.assertRaises(NonSizeWorkbookError) as caught:
                read_xlsx_size_sheet(
                    path,
                    path.name,
                    ("尺寸&工艺", "尺码表", "尺寸表"),
                    "裁床要求",
                    "1",
                )
        self.assertIn("非尺寸工艺单", str(caught.exception))
        self.assertIn("无尺寸/尺码页签", str(caught.exception))

    def test_size_titled_sheet_without_boundary_is_still_an_exception(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "YD184连衣裙.xlsx"
            write_workbook(
                path,
                [
                    ("跳码尺码表", [(1, ["SPU", "YD150"]), (2, ["尺码", "S", "M"])]),
                ],
            )
            with self.assertRaises(ValueError) as caught:
                read_xlsx_size_sheet(
                    path,
                    path.name,
                    ("尺寸&工艺", "尺码表", "尺寸表"),
                    "裁床要求",
                    "1",
                )
        self.assertNotIsInstance(caught.exception, NonSizeWorkbookError)
        self.assertIn("do not contain boundary label", str(caught.exception))

    def test_reads_alias_and_stops_before_boundary(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "sample.xlsx"
            with zipfile.ZipFile(path, "w") as archive:
                archive.writestr(
                    "xl/workbook.xml",
                    '<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
                    '<sheet name="尺码表" sheetId="1" r:id="rId1"/></sheets></workbook>',
                )
                archive.writestr(
                    "xl/_rels/workbook.xml.rels",
                    '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>',
                )
                archive.writestr(
                    "xl/worksheets/sheet1.xml",
                    '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
                    '<row r="1"><c r="A1" t="inlineStr"><is><t>款号</t></is></c><c r="B1" t="inlineStr"><is><t>AR675S27</t></is></c></row>'
                    '<row r="3"><c r="A3" t="inlineStr"><is><t>裁床要求</t></is></c></row>'
                    '</sheetData><mergeCells count="1"><mergeCell ref="A1:A2"/></mergeCells></worksheet>',
                )
            result = read_xlsx_size_sheet(path, path.name, ("尺寸&工艺", "尺码表", "尺寸表"), "裁床要求", "9")
        self.assertEqual(result.alias, "尺码表")
        self.assertEqual(result.style_no, "AR675S27")
        self.assertEqual(result.copy_range, "A1:B2")
        self.assertEqual(result.merged_cells_count, 1)

    def test_sheet_name_containing_dimensions_has_priority(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "sample.xlsx"
            write_workbook(
                path,
                [
                    ("2026年7月更新工艺说明", [(1, ["款号", "YS418"]), (8, ["裁床要求"])]),
                    ("2025年12月尺寸表", [(1, ["款号", "YS418"]), (4, ["裁床要求"])]),
                ],
            )
            result = read_xlsx_size_sheet(
                path,
                path.name,
                ("尺寸&工艺", "尺码表", "尺寸表"),
                "裁床要求",
                "1",
            )
        self.assertEqual(result.alias, "2025年12月尺寸表")
        self.assertEqual(result.boundary_row, 4)

    def test_boundary_fallback_prefers_updated_sheet(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "sample.xlsx"
            write_workbook(
                path,
                [
                    ("首单尺码表", [(1, ["款号", "YSS589"]), (4, ["裁床要求"])]),
                    (
                        "2026-05-12退改更新尺码表",
                        [(1, ["款号", "YSS589"]), (6, ["裁床要求"])],
                    ),
                ],
            )
            result = read_xlsx_size_sheet(
                path,
                path.name,
                ("尺寸&工艺", "尺码表", "尺寸表"),
                "裁床要求",
                "1",
            )
        self.assertEqual(result.alias, "2026-05-12退改更新尺码表")
        self.assertEqual(result.boundary_row, 6)

    def test_equally_ranked_boundary_sheets_require_review(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "sample.xlsx"
            write_workbook(
                path,
                [
                    ("尺码表A", [(1, ["款号", "YP639"]), (4, ["裁床要求"])]),
                    ("尺码表B", [(1, ["款号", "YP639"]), (4, ["裁床要求"])]),
                ],
            )
            with self.assertRaisesRegex(ValueError, "Multiple equally preferred"):
                read_xlsx_size_sheet(
                    path,
                    path.name,
                    ("尺寸&工艺", "尺码表", "尺寸表"),
                    "裁床要求",
                    "1",
                )

    def test_returned_revision_beats_reference_copy(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "sample.xlsx"
            write_workbook(
                path,
                [
                    (
                        "退改后尺寸&工艺",
                        [(1, ["款号", "YSS538"]), (6, ["裁床要求"])],
                    ),
                    (
                        "退改前尺寸表--资料保留，无需参考",
                        [(1, ["款号", "YSS538"]), (8, ["裁床要求"])],
                    ),
                ],
            )
            result = read_xlsx_size_sheet(
                path,
                path.name,
                ("尺寸&工艺", "尺码表", "尺寸表"),
                "裁床要求",
                "1",
            )
        self.assertEqual(result.alias, "退改后尺寸&工艺")
        self.assertEqual(result.boundary_row, 6)

    def test_sheet_ending_with_update_dimensions_has_highest_priority(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "sample.xlsx"
            write_workbook(
                path,
                [
                    (
                        "2026年7月尺寸表",
                        [(1, ["款号", "YS888"]), (4, ["裁床要求"])],
                    ),
                    (
                        "2026-06-10退改更新尺寸表",
                        [(1, ["款号", "YS888"]), (6, ["裁床要求"])],
                    ),
                    (
                        "2026-05-01更新尺寸",
                        [(1, ["款号", "YS888"]), (8, ["裁床要求"])],
                    ),
                ],
            )
            result = read_xlsx_size_sheet(
                path,
                path.name,
                ("尺寸&工艺", "尺码表", "尺寸表"),
                "裁床要求",
                "1",
            )
        self.assertEqual(result.alias, "2026-05-01更新尺寸")
        self.assertEqual(result.boundary_row, 8)

    def test_pre_revision_size_page_is_cropped_at_its_boundary_as_extra_sheet(self) -> None:
        """AR0024S27 shape: the 退改更新 page wins as primary and the
        pre-revision 尺寸&工艺 page is cropped at its own 裁床要求 boundary,
        exactly like the primary tab; rows below the boundary are dropped."""
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "sample.xlsx"
            write_workbook(
                path,
                [
                    ("下单表", [(1, ["款号", "AR0024S27"])]),
                    (
                        "尺寸&工艺",
                        [
                            (1, ["款号", "AR0024S27"]),
                            (7, ["裁床要求"]),
                            (11, ["", "退改前工艺留档"]),
                        ],
                    ),
                    ("2026-12-01退改更新尺寸表", [(1, ["款号", "AR0024S27"]), (6, ["裁床要求"])]),
                    (
                        "尺码表",
                        [
                            (1, ["尺码", "S", "M"]),
                            (2, ["胸围", "90", "94"]),
                            (4, ["裁床要求"]),
                            (5, ["车间要求"]),
                        ],
                    ),
                    ("大货BOM", [(1, ["BOM", "面料"])]),
                ],
            )
            result = read_xlsx_size_sheet(
                path,
                path.name,
                ("尺寸&工艺", "尺码表", "尺寸表"),
                "裁床要求",
                "1",
            )
        self.assertEqual(result.alias, "2026-12-01退改更新尺寸表")
        self.assertEqual(len(result.extra_sheets), 1)
        extra = result.extra_sheets[0]
        self.assertEqual(extra.title, "尺寸&工艺")
        self.assertEqual(extra.boundary_row, 7)
        self.assertEqual(extra.copy_range, "A1:B1")
        self.assertEqual(extra.rows, [["款号", "AR0024S27"]])
        self.assertEqual(extra.image_count, 0)
        self.assertEqual(extra.merged_cells_count, 0)
        # The exact 尺码表 tab keeps its companion role but is cropped at its
        # own 裁床要求 boundary like every other size tab.
        assert result.companion is not None
        self.assertEqual(result.companion.title, "尺码表")
        self.assertEqual(result.companion.boundary_row, 4)
        self.assertEqual(result.companion.copy_range, "A1:C2")
        self.assertEqual(
            result.companion.rows, [["尺码", "S", "M"], ["胸围", "90", "94"]]
        )

    def test_first_order_size_chart_is_cropped_as_extra_sheet_in_fallback(self) -> None:
        """Without any 尺寸-titled tab the boundary rule picks the updated
        尺码表 and the first-order page is cropped at its boundary as an extra
        tab."""
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "sample.xlsx"
            write_workbook(
                path,
                [
                    ("首单尺码表", [(1, ["款号", "YSS589"]), (4, ["裁床要求"])]),
                    ("2026-05-12退改更新尺码表", [(1, ["款号", "YSS589"]), (6, ["裁床要求"])]),
                ],
            )
            result = read_xlsx_size_sheet(
                path,
                path.name,
                ("尺寸&工艺", "尺码表", "尺寸表"),
                "裁床要求",
                "1",
            )
        self.assertEqual(result.alias, "2026-05-12退改更新尺码表")
        self.assertEqual(result.boundary_row, 6)
        self.assertEqual([extra.title for extra in result.extra_sheets], ["首单尺码表"])
        self.assertEqual(result.extra_sheets[0].boundary_row, 4)
        self.assertEqual(result.extra_sheets[0].copy_range, "A1:B1")

    def test_blank_extra_size_sheet_without_boundary_still_fails_closed(self) -> None:
        """Only the exact 尺码表 companion keeps blank pages whole; a blank
        extra size tab without a boundary still fails for review."""
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "sample.xlsx"
            write_workbook(
                path,
                [
                    ("尺寸&工艺", [(1, ["款号", "YP639"]), (4, ["裁床要求"])]),
                    ("旧尺寸页", [(1, ["", "", ""])]),
                ],
            )
            with self.assertRaisesRegex(ValueError, "旧尺寸页.*do not contain boundary label"):
                read_xlsx_size_sheet(
                    path,
                    path.name,
                    ("尺寸&工艺", "尺码表", "尺寸表"),
                    "裁床要求",
                    "1",
                )

    def test_size_titled_sheet_without_boundary_fails_closed(self) -> None:
        """A page named like a size tab but without a 裁床要求 row is not
        silently deleted as an old size page: reading fails for review."""
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "sample.xlsx"
            write_workbook(
                path,
                [
                    ("尺寸&工艺", [(1, ["款号", "YP639"]), (4, ["裁床要求"])]),
                    ("旧尺寸页", [(1, ["旧数据", "仅留档"])]),
                ],
            )
            with self.assertRaisesRegex(ValueError, "旧尺寸页.*do not contain boundary label"):
                read_xlsx_size_sheet(
                    path,
                    path.name,
                    ("尺寸&工艺", "尺码表", "尺寸表"),
                    "裁床要求",
                    "1",
                )


    def test_multiple_exact_size_chart_tabs_fail_safely(self) -> None:
        """When the primary itself is the exact 尺码表, a second exact
        尺码表 tab is not silently claimed: it is size-titled without a
        boundary, so reading fails for review."""
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "sample.xlsx"
            write_workbook(
                path,
                [
                    ("尺码表", [(1, ["款号", "YP639"]), (4, ["裁床要求"])]),
                    ("尺码表 ", [(1, ["", ""])]),
                ],
            )
            with self.assertRaisesRegex(ValueError, "尺码表"):
                read_xlsx_size_sheet(
                    path,
                    path.name,
                    ("尺寸&工艺", "尺码表", "尺寸表"),
                    "裁床要求",
                    "1",
                )


    def test_tied_size_pages_use_explicit_style_field_to_pick_source_style(self) -> None:
        """YSS506/YSS628/AR0126S27 structure: equally ranked 尺码表 plus
        style-named tabs (W003/W007/W010) with no 尺寸/尺码 keyword on their
        titles. Only an explicit 款号 header field matching the source filename
        style selects a tab; other-style tabs are neither copied nor retained."""
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "YSS628 女装上衣.xlsx"
            write_workbook(
                path,
                [
                    ("尺码表", [(1, ["款号", "YSS628"]), (2, ["尺码", "S", "M"]), (5, ["裁床要求"])]),
                    ("W003", [(1, ["款号", "W003"]), (2, ["尺码", "XS"]), (5, ["裁床要求"])]),
                    ("W007", [(1, ["款号", "W007"]), (2, ["尺码", "S"]), (5, ["裁床要求"])]),
                    ("W010", [(1, ["其它说明", "尺码表（YSW418）"]), (5, ["裁床要求"])]),
                ],
            )
            result = read_xlsx_size_sheet(
                path,
                path.name,
                ("尺寸&工艺", "尺码表", "尺寸表"),
                "裁床要求",
                "1",
            )
        self.assertEqual(result.alias, "尺码表")
        self.assertEqual(result.style_no, "YSS628")
        self.assertEqual(result.boundary_row, 5)
        self.assertEqual(result.copy_range, "A1:C4")
        self.assertIsNone(result.companion)
        self.assertEqual(result.extra_sheets, [])

    def test_tied_size_pages_without_unique_style_field_match_fail_for_review(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "YSS506 女装.xlsx"
            write_workbook(
                path,
                [
                    ("尺码表", [(1, ["款号", "YSS999"]), (5, ["裁床要求"])]),
                    ("W003", [(1, ["款号", "W003"]), (5, ["裁床要求"])]),
                ],
            )
            with self.assertRaisesRegex(ValueError, "Multiple equally preferred"):
                read_xlsx_size_sheet(
                    path,
                    path.name,
                    ("尺寸&工艺", "尺码表", "尺寸表"),
                    "裁床要求",
                    "1",
                )

    def test_tied_size_pages_with_duplicate_style_field_match_fail_for_review(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "AR0126S27.xlsx"
            write_workbook(
                path,
                [
                    ("尺码表", [(1, ["款号", "AR0126S27"]), (5, ["裁床要求"])]),
                    ("尺码表2", [(1, ["款号", "AR0126S27"]), (5, ["裁床要求"])]),
                ],
            )
            with self.assertRaisesRegex(ValueError, "Multiple equally preferred"):
                read_xlsx_size_sheet(
                    path,
                    path.name,
                    ("尺寸&工艺", "尺码表", "尺寸表"),
                    "裁床要求",
                    "1",
                )

    def test_tie_that_selects_non_companion_title_keeps_cropped_companion(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "YSS628.xlsx"
            write_workbook(
                path,
                [
                    ("尺码表", [(1, ["款号", "OTHER"]), (2, ["尺码", "S"]), (5, ["裁床要求"])]),
                    ("尺寸表", [(1, ["款号", "YSS628"]), (2, ["尺码", "M"]), (4, ["裁床要求"])]),
                ],
            )
            result = read_xlsx_size_sheet(
                path,
                path.name,
                ("尺寸&工艺", "尺码表", "尺寸表"),
                "裁床要求",
                "1",
            )
        self.assertEqual(result.alias, "尺寸表")
        assert result.companion is not None
        self.assertEqual(result.companion.title, "尺码表")
        self.assertEqual(result.companion.boundary_row, 5)
        self.assertEqual(result.companion.rows, [["款号", "OTHER"], ["尺码", "S"]])

    def test_companion_missing_boundary_fails_closed(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "sample.xlsx"
            write_workbook(
                path,
                [
                    ("更新尺寸表", [(1, ["款号", "YS1"]), (4, ["裁床要求"])]),
                    ("尺码表", [(1, ["尺码", "S"]), (2, ["胸围", "90"])]),
                ],
            )
            with self.assertRaisesRegex(ValueError, "尺码表.*do not contain boundary label"):
                read_xlsx_size_sheet(
                    path,
                    path.name,
                    ("尺寸&工艺", "尺码表", "尺寸表"),
                    "裁床要求",
                    "1",
                )

    def test_blank_companion_without_boundary_is_kept_whole_with_counts(self) -> None:
        """A blank exact 尺码表 companion without a boundary keeps the
        original whole-tab rule (including merged-cell and image totals) on
        both .xlsx and .xlsm reading paths."""
        for suffix in (".xlsx", ".xlsm"):
            with self.subTest(suffix=suffix), tempfile.TemporaryDirectory() as directory:
                path = Path(directory) / f"sample{suffix}"
                with zipfile.ZipFile(path, "w") as archive:
                    archive.writestr(
                        "xl/workbook.xml",
                        '<?xml version="1.0"?><workbook '
                        'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                        '<sheets>'
                        '<sheet name="更新尺寸表" sheetId="1" r:id="rId1"/>'
                        '<sheet name="尺码表" sheetId="2" r:id="rId2"/>'
                        '</sheets></workbook>',
                    )
                    archive.writestr(
                        "xl/_rels/workbook.xml.rels",
                        '<?xml version="1.0"?><Relationships '
                        'xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                        '<Relationship Id="rId1" Target="worksheets/sheet1.xml"/>'
                        '<Relationship Id="rId2" Target="worksheets/sheet2.xml"/>'
                        '</Relationships>',
                    )
                    archive.writestr(
                        "xl/worksheets/sheet1.xml",
                        '<?xml version="1.0"?><worksheet '
                        'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                        '<sheetData>'
                        '<row r="1"><c r="A1" t="inlineStr"><is><t>款号</t></is></c>'
                        '<c r="B1" t="inlineStr"><is><t>YS1</t></is></c></row>'
                        '<row r="4"><c r="A4" t="inlineStr"><is><t>裁床要求</t></is></c></row>'
                        '</sheetData></worksheet>',
                    )
                    archive.writestr(
                        "xl/worksheets/sheet2.xml",
                        '<?xml version="1.0"?><worksheet '
                        'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                        '<sheetData/>'
                        '<mergeCells count="2"><mergeCell ref="A1:C1"/><mergeCell ref="A2:C2"/></mergeCells>'
                        '<drawing r:id="rId1"/>'
                        '</worksheet>',
                    )
                    archive.writestr(
                        "xl/worksheets/_rels/sheet2.xml.rels",
                        '<?xml version="1.0"?><Relationships '
                        'xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                        '<Relationship Id="rId1" Target="../drawings/drawing1.xml"/>'
                        '</Relationships>',
                    )
                    archive.writestr(
                        "xl/drawings/drawing1.xml",
                        '<?xml version="1.0"?><xdr:wsDr '
                        'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
                        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                        '<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff>'
                        '<xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
                        '<xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff>'
                        '<xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'
                        '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1"/>'
                        '<xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip/></xdr:blipFill>'
                        '<xdr:spPr/></xdr:pic><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>',
                    )
                result = read_xlsx_size_sheet(
                    path,
                    path.name,
                    ("尺寸&工艺", "尺码表", "尺寸表"),
                    "裁床要求",
                    "1",
                )
                companion = result.companion
                self.assertIsNotNone(companion)
                assert companion is not None
                self.assertEqual(companion.title, "尺码表")
                self.assertIsNone(companion.boundary_row)
                self.assertEqual(companion.copy_range, "")
                self.assertEqual(companion.rows, [])
                self.assertEqual(companion.merged_cells_count, 2)
                self.assertEqual(companion.image_count, 1)


if __name__ == "__main__":
    unittest.main()

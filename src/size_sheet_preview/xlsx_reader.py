from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path, PurePosixPath
import re
import xml.etree.ElementTree as ET
import zipfile

from .extraction import (
    COMPANION_SHEET_TITLE,
    build_companion_sheet,
    build_extracted_sheet,
    find_boundary_row,
    normalize_label,
    resolve_tied_candidates_by_source_style,
    rows_have_nonempty_content,
)
from .models import NON_SIZE_WORKBOOK_REASON, CompanionSheet, ExtractedSheet, NonSizeWorkbookError
from .sheet_selection import (
    SheetSelectionError,
    contains_dimensions_keyword,
    contains_size_chart_keyword,
    select_preferred_sheet,
)


MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CELL_REF = re.compile(r"([A-Z]+)(\d+)")


@dataclass(frozen=True)
class XlsxWorksheet:
    title: str
    path: str
    index: int


@dataclass(frozen=True)
class XlsxCandidate:
    worksheet: XlsxWorksheet
    root: ET.Element
    rows: list[tuple[int, list[str]]]
    boundary_row: int


def _resolve_zip_path(base: str, target: str) -> str:
    base_path = PurePosixPath(base).parent
    parts: list[str] = []
    for part in (base_path / target.lstrip("/")).parts:
        if part == "..":
            if parts:
                parts.pop()
        elif part not in ("", "."):
            parts.append(part)
    return "/".join(parts)


def _shared_strings(archive: zipfile.ZipFile) -> list[str]:
    try:
        root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
    except KeyError:
        return []
    values: list[str] = []
    for item in root.findall(f"{{{MAIN_NS}}}si"):
        values.append("".join(node.text or "" for node in item.iter(f"{{{MAIN_NS}}}t")))
    return values


def _worksheets(archive: zipfile.ZipFile) -> list[XlsxWorksheet]:
    workbook_path = "xl/workbook.xml"
    workbook = ET.fromstring(archive.read(workbook_path))
    relationships = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    targets = {
        relationship.attrib["Id"]: relationship.attrib["Target"]
        for relationship in relationships.findall(f"{{{PKG_REL_NS}}}Relationship")
    }
    result: list[XlsxWorksheet] = []
    for index, sheet in enumerate(workbook.findall(f".//{{{MAIN_NS}}}sheet")):
        relationship_id = sheet.attrib[f"{{{REL_NS}}}id"]
        result.append(
            XlsxWorksheet(
                title=sheet.attrib["name"],
                path=_resolve_zip_path(workbook_path, targets[relationship_id]),
                index=index,
            )
        )
    return result


def _cell_value(cell: ET.Element, shared: list[str]) -> str:
    cell_type = cell.attrib.get("t", "")
    if cell_type == "inlineStr":
        return "".join(node.text or "" for node in cell.iter(f"{{{MAIN_NS}}}t"))
    value_node = cell.find(f"{{{MAIN_NS}}}v")
    value = value_node.text if value_node is not None and value_node.text is not None else ""
    if cell_type == "s" and value:
        try:
            return shared[int(value)]
        except (IndexError, ValueError):
            return value
    if cell_type == "b":
        return "TRUE" if value == "1" else "FALSE"
    return value


def _column_index(letters: str) -> int:
    result = 0
    for letter in letters:
        result = result * 26 + ord(letter) - 64
    return result


def _parse_rows(root: ET.Element, shared: list[str]) -> list[tuple[int, list[str]]]:
    rows: list[tuple[int, list[str]]] = []
    for row in root.findall(f".//{{{MAIN_NS}}}sheetData/{{{MAIN_NS}}}row"):
        row_number = int(row.attrib["r"])
        values: dict[int, str] = {}
        for cell in row.findall(f"{{{MAIN_NS}}}c"):
            match = CELL_REF.fullmatch(cell.attrib.get("r", ""))
            if not match:
                continue
            values[_column_index(match.group(1))] = _cell_value(cell, shared)
        max_column = max(values, default=0)
        rows.append((row_number, [values.get(index, "") for index in range(1, max_column + 1)]))
    return rows


def _image_count(
    archive: zipfile.ZipFile,
    worksheet_path: str,
    root: ET.Element,
    boundary_row: int,
) -> int:
    drawing = root.find(f"{{{MAIN_NS}}}drawing")
    if drawing is None:
        return 0
    relationship_id = drawing.attrib.get(f"{{{REL_NS}}}id")
    rel_path = str(PurePosixPath(worksheet_path).parent / "_rels" / f"{PurePosixPath(worksheet_path).name}.rels")
    try:
        relationships = ET.fromstring(archive.read(rel_path))
    except KeyError:
        return 0
    target = ""
    for relationship in relationships.findall(f"{{{PKG_REL_NS}}}Relationship"):
        if relationship.attrib.get("Id") == relationship_id:
            target = relationship.attrib.get("Target", "")
            break
    if not target:
        return 0
    drawing_path = _resolve_zip_path(worksheet_path, target)
    try:
        drawing_root = ET.fromstring(archive.read(drawing_path))
    except KeyError:
        return 0
    count = 0
    for anchor in list(drawing_root):
        if not any(element.tag.rsplit("}", 1)[-1] == "pic" for element in anchor.iter()):
            continue
        from_node = next(
            (element for element in list(anchor) if element.tag.rsplit("}", 1)[-1] == "from"),
            None,
        )
        if from_node is None:
            count += 1
            continue
        row_node = next(
            (element for element in list(from_node) if element.tag.rsplit("}", 1)[-1] == "row"),
            None,
        )
        if row_node is None or row_node.text is None:
            count += 1
            continue
        # Drawing anchors are zero-based. Only count images retained above 裁床要求.
        if int(row_node.text) + 1 < boundary_row:
            count += 1
    return count


def _whole_tab_image_count(archive: zipfile.ZipFile, worksheet_path: str, root: ET.Element) -> int:
    """Count every picture on a whole-tab-retained sheet (no boundary crop)."""
    # A boundary row far beyond any sheet makes _image_count keep every anchor.
    return _image_count(archive, worksheet_path, root, 10**9)


def read_xlsx_size_sheet(
    path: Path,
    source_name: str,
    aliases: tuple[str, ...],
    boundary_label: str,
    revision: str,
) -> ExtractedSheet:
    # Kept in the public signature for backward-compatible configuration/reporting.
    # Selection is now driven by the confirmed "尺寸" keyword + boundary rule.
    _ = aliases
    with zipfile.ZipFile(path) as archive:
        shared = _shared_strings(archive)
        worksheets = _worksheets(archive)
        named = [worksheet for worksheet in worksheets if contains_dimensions_keyword(worksheet.title)]
        pool = named if named else worksheets
        # Extra size tabs may carry 「尺码」without 「尺寸」, so the boundary
        # search covers every size-titled worksheet as well as the primary pool.
        searched: dict[int, tuple[ET.Element, list[tuple[int, list[str]]], int | None]] = {}
        for worksheet in worksheets:
            if named and worksheet not in pool and not contains_size_chart_keyword(worksheet.title):
                continue
            root = ET.fromstring(archive.read(worksheet.path))
            rows = _parse_rows(root, shared)
            searched[worksheet.index] = (root, rows, find_boundary_row(rows, boundary_label))
        candidates: list[XlsxCandidate] = []
        for worksheet in pool:
            root, rows, boundary_row = searched[worksheet.index]
            if boundary_row is not None:
                candidates.append(
                    XlsxCandidate(
                        worksheet=worksheet,
                        root=root,
                        rows=rows,
                        boundary_row=boundary_row,
                    )
                )
        if not candidates:
            names = ", ".join(sheet.title for sheet in worksheets)
            if named:
                raise ValueError(
                    f"Worksheets containing '尺寸' do not contain boundary label "
                    f"'{boundary_label}'; worksheets: {names}"
                )
            if not any(contains_size_chart_keyword(sheet.title) for sheet in worksheets):
                raise NonSizeWorkbookError(NON_SIZE_WORKBOOK_REASON)
            raise ValueError(
                f"Size worksheet(s) {names} do not contain boundary label "
                f"'{boundary_label}'; worksheets: {names}"
            )
        try:
            selected = select_preferred_sheet(
                candidates,
                title_of=lambda candidate: candidate.worksheet.title,
                tie_breaker=lambda tied: resolve_tied_candidates_by_source_style(
                    tied,
                    source_name=source_name,
                    rows_of=lambda candidate: candidate.rows,
                ),
            )
        except SheetSelectionError as exc:
            raise ValueError(str(exc)) from exc
        # Every other size-titled worksheet is retained and cropped at its own
        # 裁床要求 boundary exactly like the primary tab: the exact 「尺码表」
        # companion keeps its own companion role, every other size-titled
        # worksheet becomes an extra tab, and any extra tab without a boundary
        # row fails for review instead of being silently deleted or kept
        # uncropped. A blank exact 尺码表 companion (no non-whitespace cells)
        # with no boundary is kept whole with its merge/image totals, because
        # there is no content below a boundary to leak and its formatting and
        # images must survive; a nonblank companion without a boundary still
        # fails closed.
        companion_sheet: CompanionSheet | None = None
        extra_sheets: list[CompanionSheet] = []
        boundary_less: list[str] = []
        # The companion exists only when the primary tab itself is not the
        # exact 尺码表 (mirrors the online rule).
        primary_is_companion_title = (
            normalize_label(selected.worksheet.title) == normalize_label(COMPANION_SHEET_TITLE)
        )
        companion_matches = [
            worksheet
            for worksheet in worksheets
            if worksheet is not selected.worksheet
            and not primary_is_companion_title
            and normalize_label(worksheet.title) == normalize_label(COMPANION_SHEET_TITLE)
        ]
        if len(companion_matches) > 1:
            names = ", ".join(worksheet.title for worksheet in companion_matches)
            raise ValueError(
                f"Expected at most one exact '{COMPANION_SHEET_TITLE}' tab, "
                f"found {len(companion_matches)}: {names}"
            )
        if companion_matches:
            companion_worksheet = companion_matches[0]
            companion_root, companion_rows, companion_boundary = searched[
                companion_worksheet.index
            ]
            if companion_boundary is None:
                if rows_have_nonempty_content(companion_rows):
                    boundary_less.append(companion_worksheet.title)
                else:
                    companion_merge_count = len(
                        companion_root.findall(f".//{{{MAIN_NS}}}mergeCell")
                    )
                    companion_image_count = _whole_tab_image_count(
                        archive,
                        companion_worksheet.path,
                        companion_root,
                    )
                    companion_sheet = build_companion_sheet(
                        title=companion_worksheet.title,
                        parsed_rows=companion_rows,
                        merged_cells_count=companion_merge_count,
                        image_count=companion_image_count,
                        boundary_row=None,
                        index=companion_worksheet.index,
                    )
            else:
                companion_sheet = build_companion_sheet(
                    title=companion_worksheet.title,
                    parsed_rows=companion_rows,
                    boundary_row=companion_boundary,
                    index=companion_worksheet.index,
                )
        for worksheet in worksheets:
            if not contains_size_chart_keyword(worksheet.title):
                continue
            if worksheet is selected.worksheet or (
                companion_matches and worksheet is companion_matches[0]
            ):
                continue
            _root, rows, boundary_row = searched[worksheet.index]
            if boundary_row is None:
                boundary_less.append(worksheet.title)
                continue
            merge_count = len(_root.findall(f".//{{{MAIN_NS}}}mergeCell"))
            extra_sheets.append(
                build_companion_sheet(
                    title=worksheet.title,
                    parsed_rows=rows,
                    merged_cells_count=merge_count,
                    image_count=_whole_tab_image_count(archive, worksheet.path, _root),
                    boundary_row=boundary_row,
                    index=worksheet.index,
                )
            )
        if boundary_less:
            raise ValueError(
                f"Size worksheet(s) {', '.join(boundary_less)} do not contain boundary label "
                f"'{boundary_label}'; failing for review instead of silently dropping them"
            )
        merge_count = len(selected.root.findall(f".//{{{MAIN_NS}}}mergeCell"))
        image_count = _image_count(
            archive,
            selected.worksheet.path,
            selected.root,
            selected.boundary_row,
        )
        return build_extracted_sheet(
            alias=selected.worksheet.title,
            source_name=source_name,
            parsed_rows=selected.rows,
            boundary_row=selected.boundary_row,
            revision=revision,
            merged_cells_count=merge_count,
            image_count=image_count,
            companion=companion_sheet,
            extra_sheets=extra_sheets,
        )

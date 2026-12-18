from __future__ import annotations

from collections.abc import Callable, Sequence
import csv
from dataclasses import replace
import hashlib
import io
import json
import re
import unicodedata

from .models import CompanionSheet, ExtractedSheet, StyleRowDecision


ROW_PREFIX = re.compile(r"(?m)^\[row=(\d+)\] ")
STYLE_PATTERN = re.compile(
    r"(?<![A-Z0-9])([A-Z]{1,8}\d[A-Z0-9]*)(?![A-Z0-9])"
)
NUMERIC_STYLE_PATTERN = re.compile(r"^\d{3,6}$")
LEADING_NUMERIC_STYLE_PATTERN = re.compile(r"^\s*(\d{3,6})(?!\d)")

# Online workbooks may carry a supplemental size-chart tab whose normalized
# title is exactly this value; it is retained next to the primary dimensions
# tab and cropped at its own 裁床要求 boundary like every other size tab.
COMPANION_SHEET_TITLE = "尺码表"


def normalize_label(value: object) -> str:
    text = unicodedata.normalize("NFKC", str(value or ""))
    text = re.sub(r"\s+", "", text)
    return text.strip("：:;；")


def _style_numbers(value: object, *, allow_leading_numeric: bool) -> list[str]:
    text = unicodedata.normalize("NFKC", str(value or "")).upper().strip()
    text = re.sub(r"\s+", "", text)
    alpha_numeric = [
        match.group(1)
        for match in STYLE_PATTERN.finditer(text)
        if not match.group(1).startswith("BOM")
    ]
    if alpha_numeric:
        return list(dict.fromkeys(alpha_numeric))
    if NUMERIC_STYLE_PATTERN.fullmatch(text):
        return [text]
    if allow_leading_numeric:
        match = LEADING_NUMERIC_STYLE_PATTERN.match(text)
        if match:
            return [match.group(1)]
    return []


def normalize_style(value: object) -> str:
    styles = _style_numbers(value, allow_leading_numeric=True)
    return styles[0] if styles else ""


def column_name(index: int) -> str:
    if index < 1:
        raise ValueError("Column index is 1-based")
    result = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        result = chr(65 + remainder) + result
    return result


def parse_annotated_csv(value: str) -> list[tuple[int, list[str]]]:
    matches = list(ROW_PREFIX.finditer(value))
    parsed: list[tuple[int, list[str]]] = []
    for index, match in enumerate(matches):
        end = matches[index + 1].start() if index + 1 < len(matches) else len(value)
        record = value[match.end():end].rstrip("\r\n")
        rows = list(csv.reader(io.StringIO(record)))
        if len(rows) != 1:
            raise ValueError(f"Expected one CSV record for row {match.group(1)}, got {len(rows)}")
        parsed.append((int(match.group(1)), [str(cell) for cell in rows[0]]))
    return parsed


DECLARED_SIZE_TITLE_KEYWORDS = ("尺寸表", "尺码表")
DECLARED_SIZE_TITLE_PATTERN = re.compile("|".join(DECLARED_SIZE_TITLE_KEYWORDS))
DECLARED_STYLE_SEPARATOR = re.compile(r"[、,，/／&＆+＋;；·]+")
DECLARED_STYLE_PREFIX_CHARS = re.compile(r"^[A-Z0-9\s、,，/／&＆+＋;；·\-]+$")
STYLE_HEADER_ROW_LIMIT = 15


CONCATENATED_STYLE_TOKEN = re.compile(r"\d[A-Z]{2,}\d")


def _is_concatenated_style_token(token: str) -> bool:
    """Whether one token is two style codes fused without a separator.

    ``YSW409YSW416`` matches the single style-token regex and would otherwise
    be accepted as a made-up style. Only style-title and 款号-field parsing use
    this guard; ordinary file-name/BOM normalization keeps its legacy behavior.
    """
    return bool(CONCATENATED_STYLE_TOKEN.search(token))


def _is_pure_style_part(part: str) -> bool:
    if not part or part.startswith("BOM"):
        return False
    if _is_concatenated_style_token(part):
        return False
    match = STYLE_PATTERN.fullmatch(part)
    return bool(match and match.group(1) == part)


def _concatenated_style_tokens(value: object) -> list[str]:
    text = unicodedata.normalize("NFKC", str(value or "")).upper()
    return [
        match.group(1)
        for match in STYLE_PATTERN.finditer(text)
        if _is_concatenated_style_token(match.group(1))
    ]


def _labeled_style_numbers(rows: list[tuple[int, list[str]]]) -> list[str]:
    """Styles from 款号 cells in the absolute header region (rows 1..15).

    Only cells next to the label are consulted, preserving the original rule.
    Multiple 款号 fields that disagree fail closed instead of silently
    validating only the first field.
    """
    declared: list[tuple[str, ...]] = []
    for row_number, cells in rows:
        if not 1 <= row_number <= STYLE_HEADER_ROW_LIMIT:
            continue
        for index, value in enumerate(cells):
            if normalize_label(value) != "款号":
                continue
            found: list[str] = []
            for candidate in cells[index + 1:index + 5]:
                if normalize_label(candidate) == "款号":
                    break
                concatenated = _concatenated_style_tokens(candidate)
                if concatenated:
                    raise ValueError(
                        f"Concatenated style token(s) in 款号 field: {'、'.join(concatenated)}"
                    )
                found.extend(_style_numbers(candidate, allow_leading_numeric=False))
            if found:
                styles = tuple(dict.fromkeys(found))
                if styles not in declared:
                    declared.append(styles)
    if len(declared) > 1:
        lists = "; ".join("、".join(item) for item in declared)
        raise ValueError(f"Conflicting style numbers in 款号 fields: {lists}")
    return list(declared[0]) if declared else []


def resolve_tied_candidates_by_source_style(
    candidates: Sequence[object],
    *,
    source_name: str,
    rows_of: Callable[[object], list[tuple[int, list[str]]]],
) -> object | None:
    """Pick the single tied candidate whose 款号 field names the source style.

    Only an explicit 款号 field in the absolute header region (rows 1..15) is
    consulted, using the same parsing/validation rule as extraction; prose
    cells such as ``尺码表（YSW418）`` never qualify. The source style comes from
    the source file name. Exactly one candidate matching that style is
    selected; a missing source style, zero matches or several matches return
    ``None`` so the caller keeps its fail-closed ambiguity error instead of
    guessing.
    """
    source_styles = _style_numbers(source_name, allow_leading_numeric=True)
    if len(source_styles) != 1:
        return None
    source_style = source_styles[0]
    matches = [
        candidate
        for candidate in candidates
        if source_style in _labeled_style_numbers(rows_of(candidate))
    ]
    if len(matches) == 1:
        return matches[0]
    return None


def _declared_style_numbers_in_cell(value: object) -> list[str]:
    """Parse an explicit shared size-sheet title cell.

    Only the header region is inspected by the caller. A cell qualifies only
    when it contains exactly one 「尺寸表」/「尺码表」 keyword, nothing after the
    keyword declares another style, and the text immediately before it is a
    pure style list (style tokens separated by common punctuation), e.g.
    ``YSW409、YSW416、YSW418尺寸表（单位：厘米）``. Notes, sentences, BOM rows,
    color names and arbitrary cells that merely mention a style-like token do
    not qualify, so they can never expand the style attribution.

    Ambiguous declarations fail closed: multiple keywords in one cell,
    style tokens after the keyword, whitespace-separated style tokens, or a
    hyphenated style range raise ``ValueError`` instead of silently dropping
    or merging styles. Pure numeric prefixes such as ``2026尺寸表`` are not
    style declarations and are ignored so single-style behavior is unchanged.
    """
    raw = unicodedata.normalize("NFKC", str(value or "")).strip()
    text = raw.upper()
    matches = list(DECLARED_SIZE_TITLE_PATTERN.finditer(text))
    if not matches:
        return []
    prefix = text[:matches[0].start()].strip()
    prefix_tokens = [
        found.group(1)
        for found in STYLE_PATTERN.finditer(prefix)
        if not found.group(1).startswith("BOM")
    ]
    style_like = bool(prefix_tokens)
    if len(matches) > 1:
        # ``尺寸表/尺码表说明`` and similar prose are ordinary notes. Only a
        # style-bearing prefix makes multiple keywords a conflicting
        # declaration that must fail closed.
        if style_like:
            raise ValueError(f"Multiple size-sheet title keywords in one cell: {raw}")
        return []
    match = matches[0]
    suffix = text[match.end():]
    suffix_styles = [
        found.group(1)
        for found in STYLE_PATTERN.finditer(suffix)
        if not found.group(1).startswith("BOM")
    ]
    if not prefix or not DECLARED_STYLE_PREFIX_CHARS.fullmatch(prefix):
        # Not a title-shaped declaration (``尺码表（YSW418）``, prose or a
        # date range). Ignore it and preserve the legacy single-style
        # fallback instead of turning the whole source abnormal.
        return []
    for token in prefix_tokens:
        if _is_concatenated_style_token(token):
            raise ValueError(f"Concatenated style token in size-sheet title: {raw}")
    if suffix_styles and style_like:
        # ``YSW409尺寸表（YSW416用）`` / ``YSW409尺寸表YSW416`` declares a
        # second style after the keyword: fail closed instead of guessing.
        raise ValueError(
            f"Style number(s) after size-sheet keyword in title cell: {raw}"
        )
    if not style_like:
        # Before-keyword content carries no style code (pure year, numeric
        # range or note); this is not a shared declaration.
        return []
    if "-" in prefix:
        if len(prefix_tokens) >= 2:
            raise ValueError(
                f"Ambiguous hyphenated style declaration in size-sheet title: {raw}"
            )
        # A single style plus a year/annotation (``YSW409-2026尺寸表``) keeps
        # legacy single-style handling.
        return []
    parts = DECLARED_STYLE_SEPARATOR.split(prefix)
    stripped = [part.strip() for part in parts]
    if any(re.search(r"\s", part) for part in stripped):
        whitespace_tokens = [token for part in stripped for token in part.split()]
        if all(_is_pure_style_part(token) for token in whitespace_tokens):
            raise ValueError(f"Whitespace-separated style list in size-sheet title: {raw}")
        # ``YSW 409尺寸表`` is malformed text, not an explicit shared list.
        return []
    if any(not part for part in stripped):
        if style_like:
            raise ValueError(f"Malformed style list in size-sheet title: {raw}")
        return []
    if all(NUMERIC_STYLE_PATTERN.fullmatch(part) for part in stripped):
        return []
    styles: list[str] = []
    for part in stripped:
        if not _is_pure_style_part(part):
            raise ValueError(f"Unsupported style token in size-sheet title: {raw}")
        styles.append(part)
    return list(dict.fromkeys(styles))


def _declared_size_title_styles(rows: list[tuple[int, list[str]]]) -> list[str]:
    """Styles explicitly declared by a size-sheet title in the header region.

    Multiple header cells declaring different lists are ambiguous and fail
    closed instead of picking one. Header rows beyond the absolute row 15 are
    never inspected, and the per-style BOM/material tabs are never passed
    here: only the selected primary size page's rows are scanned.
    """
    declared: list[tuple[str, ...]] = []
    for row_number, cells in rows:
        if not 1 <= row_number <= STYLE_HEADER_ROW_LIMIT:
            continue
        for value in cells:
            styles = _declared_style_numbers_in_cell(value)
            if styles and tuple(styles) not in declared:
                declared.append(tuple(styles))
    if len(declared) > 1:
        lists = "; ".join("、".join(item) for item in declared)
        raise ValueError(f"Conflicting style lists in size-sheet titles: {lists}")
    return list(declared[0]) if declared else []


def find_style_numbers(rows: list[tuple[int, list[str]]], source_name: str) -> list[str]:
    """Resolve style numbers with explicit shared size titles taking priority.

    A pure ``styles + 尺寸表/尺码表`` declaration in the header authoritatively
    lists the shared styles; a conflicting 款号 field fails closed. Without
    such a declaration the original 款号-field rule and file-name fallback
    remain unchanged.
    """
    declared = _declared_size_title_styles(rows)
    labeled = _labeled_style_numbers(rows)
    if declared:
        unknown = [style for style in labeled if style not in declared]
        if unknown:
            raise ValueError(
                f"Style number(s) in 款号 field ({', '.join(labeled)}) conflict with "
                f"size-sheet title ({', '.join(declared)})"
            )
        return declared
    if labeled:
        return labeled
    concatenated = _concatenated_style_tokens(source_name)
    if concatenated:
        raise ValueError(
            f"Concatenated style token(s) in source name: {'、'.join(concatenated)}"
        )
    return _style_numbers(source_name, allow_leading_numeric=True)


def find_sheet_style_numbers(
    rows: list[tuple[int, list[str]]], source_name: str
) -> list[str]:
    """All styles a size sheet may be synced for.

    Multi-style attribution is accepted only when an explicit header size-sheet
    title declares it; multiple styles found only in the 款号 field or file
    name keep the legacy fail-closed behavior.
    """
    declared = _declared_size_title_styles(rows)
    styles = find_style_numbers(rows, source_name)
    if len(styles) > 1 and not declared:
        raise ValueError(f"Multiple style numbers found: {', '.join(styles)}")
    return styles


def find_style_number(rows: list[tuple[int, list[str]]], source_name: str) -> str:
    styles = find_style_numbers(rows, source_name)
    if len(styles) > 1:
        raise ValueError(f"Multiple style numbers found: {', '.join(styles)}")
    return styles[0] if styles else ""


def find_boundary_row(rows: list[tuple[int, list[str]]], boundary_label: str) -> int | None:
    expected = normalize_label(boundary_label)
    for row_number, cells in rows:
        if any(normalize_label(cell) == expected for cell in cells):
            return row_number
    return None


def _content_hash(payload: dict) -> str:
    return hashlib.sha256(
        json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    ).hexdigest()


def rows_have_nonempty_content(parsed_rows: Sequence[tuple[int, Sequence[str]]]) -> bool:
    """Return whether any cell in parsed rows has non-whitespace content."""
    return any(str(value).strip() for _, cells in parsed_rows for value in cells)


def build_companion_sheet(
    *,
    title: str,
    parsed_rows: list[tuple[int, list[str]]],
    merged_cells_count: int = 0,
    image_count: int = 0,
    boundary_row: int | None = None,
    index: int = 0,
) -> CompanionSheet:
    """Normalize a retained tab into a compact verification snapshot.

    Trailing blank rows and blank columns are trimmed so verification never
    stores or compares a large blank grid. A tab with no cell content at all
    (it may still carry formatting or images) stays a companion with an empty
    compact range, so the identified tab is kept instead of being deleted.

    When ``boundary_row`` is set (an extra size tab or the exact 尺码表
    companion) only rows before that first 裁床要求 row are kept, mirroring the
    primary tab. The workbook-level merge/image totals cover the whole tab and
    cannot be split at the boundary from the read side, so they are stored as
    0, excluded from the hash and not asserted after the copy is cropped; the
    retained grid itself (range and cells) is the verifiable content.
    ``boundary_row=None`` keeps the whole tab and its merge/image totals; that
    is used for legacy snapshots and for a blank exact 尺码表 companion that has
    no 裁床要求 boundary (no cell content means nothing below a boundary can
    leak, so formatting and images are preserved).
    """
    if boundary_row is not None:
        if boundary_row < 1:
            raise ValueError("Boundary row must be >= 1")
        parsed_rows = [
            (row_number, cells)
            for row_number, cells in parsed_rows
            if row_number < boundary_row
        ]
        merged_cells_count = 0
        image_count = 0
    last_row = 0
    last_column = 0
    for row_number, cells in parsed_rows:
        for index, value in enumerate(cells, start=1):
            if str(value).strip():
                last_row = max(last_row, row_number)
                last_column = max(last_column, index)
    rows: list[list[str]] = []
    cells_by_coordinate: dict[str, str] = {}
    if last_row >= 1:
        rows_by_number = {number: cells for number, cells in parsed_rows}
        for row_number in range(1, last_row + 1):
            cells = rows_by_number.get(row_number, [])
            row = [str(value) for value in cells[:last_column]]
            row.extend([""] * (last_column - len(row)))
            rows.append(row)
            for column_index, value in enumerate(row, start=1):
                if value != "":
                    cells_by_coordinate[f"{column_name(column_index)}{row_number}"] = value
    copy_range = f"A1:{column_name(last_column)}{last_row}" if last_row >= 1 else ""
    # Only verifiable counts (never volatile image/merge ids) enter the hash so
    # a companion image or merge count change flips the extraction hash and the
    # preview compare reports an update. Image placement or formatting changes
    # that keep these counts identical stay undetected by design.
    payload: dict = {
        "range": copy_range,
        "cells": sorted(cells_by_coordinate.items()),
    }
    if boundary_row is None:
        payload["merged_cells_count"] = merged_cells_count
        payload["image_count"] = image_count
    content_hash = _content_hash(payload)
    return CompanionSheet(
        title=title,
        copy_range=copy_range,
        rows=rows,
        merged_cells_count=merged_cells_count,
        image_count=image_count,
        content_hash=content_hash,
        boundary_row=boundary_row,
        index=index,
    )


def _validate_compact_chunk_rows(
    parsed_rows: list[tuple[int, list[str]]],
    *,
    a1_range: str,
    start_row: int,
    end_row: int,
    description: str,
) -> None:
    """Fail closed on row markers that do not belong to the requested chunk.

    Only an explicitly empty payload is a blank page. A non-empty payload
    must carry at least one parsable ``[row=N]`` record, and every marker must
    fall inside the requested absolute row range, appear once and stay in
    ascending order. Otherwise a degraded or malformed response could look
    blank and prune a companion tab or shift cells across chunk boundaries.
    """
    if not parsed_rows:
        raise ValueError(
            f"{description} read of range {a1_range} returned a non-empty "
            "annotated_csv without any parsable row records"
        )
    previous_row = start_row - 1
    for row_number, _ in parsed_rows:
        if row_number < start_row or row_number > end_row:
            raise ValueError(
                f"{description} read of range {a1_range} returned unexpected "
                f"absolute row marker {row_number} outside {start_row}-{end_row}"
            )
        if row_number <= previous_row:
            raise ValueError(
                f"{description} read of range {a1_range} returned duplicate or "
                f"out-of-order absolute row marker {row_number}"
            )
        previous_row = row_number


def read_compact_grid(
    *,
    fetch_range: Callable[[str], dict],
    title: str,
    row_count: int,
    column_count: int,
    description: str,
    merged_cells_count: int = 0,
    image_count: int = 0,
    chunk_size: int = 80,
    crop_at_boundary_label: str | None = None,
    allow_blank_without_boundary: bool = False,
    sheet_index: int = 0,
) -> CompanionSheet:
    """Read a whole tab in bounded row chunks and reduce it to its compact grid.

    ``fetch_range`` takes one ``A1:..`` range and returns the csv-get payload.
    Row numbers from the annotated CSV stay absolute, so chunk boundaries
    cannot shift cells. Responses fail closed: a truncated read (``has_more``),
    a payload without an ``annotated_csv`` string, or a non-empty payload
    without valid absolute row records raises instead of being silently
    treated as a blank grid. Only an explicitly empty string is a blank page;
    sparse chunks that omit entirely blank rows stay valid. Shared by the
    source scan and target verification.

    With ``crop_at_boundary_label`` the first row whose normalized value equals
    the label becomes the boundary; only rows before it are kept (the boundary
    row itself is excluded, exactly like the primary tab) and no later chunk is
    read. Used for the exact 尺码表 companion and extra size tabs alike. A tab
    that never shows the label in its grid read fails closed for review instead
    of being kept unverified. ``allow_blank_without_boundary`` keeps a tab with
    no non-whitespace cell content whole instead (used only for the exact
    尺码表 companion, where a blank tab has nothing below a boundary to leak
    and its formatting/images must be preserved); extra size tabs leave it
    disabled and still fail closed when blank without a boundary.
    """
    expected_boundary = (
        normalize_label(crop_at_boundary_label)
        if crop_at_boundary_label is not None
        else None
    )
    boundary_row: int | None = None
    parsed_rows: list[tuple[int, list[str]]] = []
    if row_count >= 1:
        last_column = column_name(column_count)
        start_row = 1
        while start_row <= row_count:
            end_row = min(start_row + chunk_size - 1, row_count)
            a1_range = f"A{start_row}:{last_column}{end_row}"
            data = fetch_range(a1_range)
            if data.get("has_more"):
                raise ValueError(
                    f"{description} read was truncated inside range {a1_range}"
                )
            csv_payload = data.get("annotated_csv")
            if not isinstance(csv_payload, str):
                raise ValueError(
                    f"{description} read of range {a1_range} did not return an "
                    "annotated_csv string"
                )
            # An explicitly empty string is a legitimate blank page. Any
            # other payload must prove it is a real, in-range annotated read.
            if csv_payload != "":
                chunk_rows = parse_annotated_csv(csv_payload)
                _validate_compact_chunk_rows(
                    chunk_rows,
                    a1_range=a1_range,
                    start_row=start_row,
                    end_row=end_row,
                    description=description,
                )
                if expected_boundary is not None:
                    chunk_boundary = find_boundary_row(
                        chunk_rows, crop_at_boundary_label or ""
                    )
                    if chunk_boundary is not None:
                        boundary_row = chunk_boundary
                        parsed_rows.extend(
                            (row_number, cells)
                            for row_number, cells in chunk_rows
                            if row_number < boundary_row
                        )
                        break
                parsed_rows.extend(chunk_rows)
            start_row = end_row + 1
    if expected_boundary is not None and boundary_row is None:
        if not (
            allow_blank_without_boundary
            and not rows_have_nonempty_content(parsed_rows)
        ):
            raise ValueError(
                f"{description} was qualified by a boundary cell search but "
                f"{crop_at_boundary_label!r} is missing from the compact grid read; "
                "refusing to keep it with unverified content"
            )
    return build_companion_sheet(
        title=title,
        parsed_rows=parsed_rows,
        merged_cells_count=merged_cells_count,
        image_count=image_count,
        boundary_row=boundary_row,
        index=sheet_index,
    )


def build_extracted_sheet(
    *,
    alias: str,
    source_name: str,
    parsed_rows: list[tuple[int, list[str]]],
    boundary_row: int,
    revision: str,
    merged_cells_count: int,
    image_count: int,
    companion: CompanionSheet | None = None,
    extra_sheets: Sequence[CompanionSheet] | None = None,
) -> ExtractedSheet:
    extras = list(extra_sheets or [])
    # The target workbook cannot hold two tabs with the same normalized title,
    # and trimming/verification would be ambiguous, so a collision between the
    # primary tab, the exact 尺码表 companion or any extra size tab fails for
    # review instead of silently producing an untrimmable copy.
    normalized_titles = [normalize_label(alias)]
    if companion is not None:
        normalized_titles.append(normalize_label(companion.title))
    normalized_titles.extend(normalize_label(sheet.title) for sheet in extras)
    duplicates = sorted(
        title for title in set(normalized_titles) if normalized_titles.count(title) > 1
    )
    if duplicates:
        raise ValueError(
            f"Multiple retained tabs share the normalized title(s): {', '.join(duplicates)}"
        )

    selected_by_row = {number: cells for number, cells in parsed_rows if number < boundary_row}
    selected = [(number, selected_by_row.get(number, [])) for number in range(1, boundary_row)]
    if not any(cells for _, cells in selected):
        raise ValueError("No rows exist before the boundary")

    last_nonempty_column = 0
    for _, cells in selected:
        for index, value in enumerate(cells, start=1):
            if str(value).strip():
                last_nonempty_column = max(last_nonempty_column, index)
    if last_nonempty_column == 0:
        raise ValueError("Extracted range is empty")

    normalized_rows: list[list[str]] = []
    cells_by_coordinate: dict[str, str] = {}
    for row_number, cells in selected:
        row = [str(value) for value in cells[:last_nonempty_column]]
        row.extend([""] * (last_nonempty_column - len(row)))
        normalized_rows.append(row)
        for column_index, value in enumerate(row, start=1):
            if value != "":
                cells_by_coordinate[f"{column_name(column_index)}{row_number}"] = value

    style_nos = find_sheet_style_numbers(selected, source_name)
    if not style_nos:
        raise ValueError("Unable to determine style number from sheet content or file name")
    # Keep the 款号-field style as the primary style when it is part of an
    # explicitly declared shared set, so existing single-source behavior and
    # reports remain anchored on the same style; otherwise use title order.
    labeled_styles = _labeled_style_numbers(selected)
    style_no = next(
        (style for style in labeled_styles if style in style_nos),
        style_nos[0],
    )
    last_column = column_name(last_nonempty_column)
    copy_range = f"A1:{last_column}{boundary_row - 1}"
    canonical = {
        "range": copy_range,
        "cells": sorted(cells_by_coordinate.items()),
    }
    if len(style_nos) > 1:
        # Preserve legacy single-style hashes byte-for-byte; only an explicit
        # shared sheet folds its declared style set into the hash so a change
        # to the declared sharing also flips content comparison.
        canonical["style_nos"] = style_nos
    if companion is not None:
        # The companion snapshot hash already covers the compact 尺码表 range,
        # cells and verifiable counts, so a companion-only edit flips the hash
        # even when the primary tab is unchanged.
        canonical["companion"] = {
            "title": companion.title,
            "snapshot": companion.content_hash,
        }
    if extras:
        # Each extra size tab folds its own snapshot hash in, so an edit inside
        # a single retained tab flips the extraction hash. The key exists only
        # when extras exist: single-size-page workbooks keep their exact legacy
        # hash, while old records for multi-size-page sources hash without the
        # key and therefore compare as changed, driving a real update.
        canonical["extra_sheets"] = [
            {"title": sheet.title, "snapshot": sheet.content_hash} for sheet in extras
        ]
    content_hash = _content_hash(canonical)
    return ExtractedSheet(
        alias=alias,
        style_no=style_no,
        boundary_row=boundary_row,
        copy_range=copy_range,
        used_range=copy_range,
        rows=normalized_rows,
        cells=cells_by_coordinate,
        revision=revision,
        merged_cells_count=merged_cells_count,
        image_count=image_count,
        content_hash=content_hash,
        companion=companion,
        extra_sheets=extras,
        style_nos=style_nos,
    )


EXCLUSIVE_STATUS_AFTER = re.compile(r"^\s*(?:专用|专款|专属|专供|限定)")
EXCLUSIVE_STATUS_BEFORE = re.compile(
    r"(?:仅限|仅用于|仅适用|只适用|只用于|仅供|专供|适用于|仅)\s*$"
)
NEGATED_EXCLUSIVE_CONTEXT = re.compile(
    r"(?:不|非|未|无|勿|并非|不是|不仅|不只|无需|无须|不需|不必)\s*$"
)
NEGATED_EXCLUSIVE_START = re.compile(
    r"^(?:不|非|未|无|勿|并非|不是|不仅|不只|无需|无须|不需|不必)"
)
COMMON_SCOPE_WORDS = ("通用", "共用", "共同", "所有", "全部")
# A 款号 label's value is normally in the next cell, but merged/layout-heavy
# headers may leave empty spacer cells first. Search a bounded window instead
# of the old first-four-cells rule; stop at the first unrelated value/label.
STYLE_FIELD_SEARCH_COLUMNS = 12
STYLE_FIELD_ANNOTATIONS = (
    "共用尺寸",
    "通用尺寸",
    "共用款",
    "通用款",
    "全部适用",
    "所有款适用",
    "均适用",
    "均可适用",
    "共用",
    "通用",
    "共同",
    "所有",
    "全部",
    "均可",
    "专用",
    "专款",
    "专属",
    "适用",
)
STYLE_FIELD_REMAINDER_CLEANUP = re.compile(r"[\s（）()【】\[\]：:;；,，、/／&＆+＋·.\-]+")
# Explicit multi-character negations that must suppress exclusivity anywhere in
# the cell. Bare 不/非/未/无/勿 remain handled only in adjacent contexts so a
# descriptive phrase such as ``不属于共用款号`` does not hide a real
# ``YSW999专用`` marker.
NEGATED_EXCLUSIVE_ANYWHERE = re.compile(
    r"(?:并非|不是|不仅|不只|不只是|不仅仅|不建议|不推荐|不需要|不适用|"
    r"不适用于|不仅限|不用于|不专门|无需|无须|不需|不必|请勿|切勿|禁止)"
)


def _style_field_value(value: object) -> tuple[list[str] | None, str, bool]:
    """Parse one 款号-field candidate conservatively.

    Returns ``(styles, warning, recognized)``. ``recognized`` is true only when
    the cell contains at least one style-like token. Compound values such as
    ``YSW418（共用）`` and ``YSW409、YSW416、YSW418通用`` are safe when every
    remainder character is a known annotation/punctuation; anything else (a
    year, a note, an unknown style-like token) yields ``styles=None`` plus a
    warning so the caller marks the header unresolved instead of keeping or
    rewriting it silently.
    """
    text = unicodedata.normalize("NFKC", str(value or "")).strip().upper()
    if not text:
        return None, "", False
    tokens = [
        found.group(1)
        for found in STYLE_PATTERN.finditer(text)
        if not found.group(1).startswith("BOM")
    ]
    if not tokens:
        return None, "", False
    concatenated = [token for token in tokens if _is_concatenated_style_token(token)]
    if concatenated:
        return (
            None,
            f"款号字段包含未分隔拼接款号：{'、'.join(concatenated)}",
            True,
        )
    remainder = STYLE_PATTERN.sub(" ", text)
    for annotation in STYLE_FIELD_ANNOTATIONS:
        remainder = remainder.replace(annotation, " ")
    remainder = STYLE_FIELD_REMAINDER_CLEANUP.sub("", remainder)
    if remainder:
        return (
            None,
            f"款号字段含无法安全识别的文本「{remainder}」，请人工确认",
            True,
        )
    return list(dict.fromkeys(tokens)), "", True


def _header_style_fields(
    source_rows: list[list[str]], width: int
) -> tuple[list[tuple[int, int, list[str]]], list[str], set[tuple[int, int]]]:
    """Locate 款号 header fields in the absolute first 15 rows.

    Returns safe ``(row, column, styles)`` fields, warnings for labels whose
    field cannot be interpreted, and metadata cells (labels plus every
    recognized value) whose whole row must never be deleted by filtering.
    """
    fields: list[tuple[int, int, list[str]]] = []
    warnings: list[str] = []
    metadata_cells: set[tuple[int, int]] = set()
    for row_number in range(1, min(len(source_rows), STYLE_HEADER_ROW_LIMIT) + 1):
        cells = source_rows[row_number - 1]
        for column_index, value in enumerate(cells, start=1):
            if normalize_label(value) != "款号":
                continue
            metadata_cells.add((row_number, column_index))
            recognized = False
            for candidate_index in range(
                column_index + 1,
                min(column_index + 1 + STYLE_FIELD_SEARCH_COLUMNS, width + 1),
            ):
                candidate = cells[candidate_index - 1]
                if normalize_label(candidate) == "款号":
                    break
                if not candidate.strip():
                    continue
                styles, warning, is_field = _style_field_value(candidate)
                if not is_field:
                    # Prose/another field label: the value is not safely
                    # recognizable, so stop rather than scanning unrelated
                    # cells further right.
                    break
                recognized = True
                metadata_cells.add((row_number, candidate_index))
                if warning:
                    warnings.append(warning)
                else:
                    fields.append((row_number, candidate_index, styles or []))
                break
            if not recognized:
                warnings.append(
                    f"表头第 {row_number} 行的款号字段为空或其后未找到可识别的款号值，请人工确认"
                )
    return fields, warnings, metadata_cells


def _style_references_in_cell(
    value: str, *, row_label: bool
) -> tuple[list[str], set[str], set[str]]:
    """Return (all styles, exclusive styles, cell styles) for one row cell.

    Exclusive attribution is deliberately conservative and only recognizes
    explicit markers immediately attached to a style (``YSW418专用``,
    ``仅限YSW418``) or a row label beginning with the style name
    (``YSW418裤子侧拼条宽``). Standalone mentions such as ``YSW888`` or
    ``参考YSW777尺寸表附件`` are ordinary references and never trigger
    deletion on their own.
    """
    text = unicodedata.normalize("NFKC", str(value or "")).upper()
    if not text.strip():
        return [], set(), set()
    # Global boundary: any negation or common-scope wording anywhere in the
    # cell means no style in that cell is treated as exclusive. Examples:
    # ``不只是YSW409专用``, ``不建议仅YSW409使用`` and
    # ``仅限YSW418（其他款通用）`` stay for every style and are audited.
    # Generic phrases like ``不属于共用款号`` are descriptive notes and do
    # not negate an otherwise explicit style-exclusive statement.
    negated = bool(NEGATED_EXCLUSIVE_ANYWHERE.search(text))
    # ``通用`` anywhere prevents a marker from being exclusive
    # (``仅限YSW418（其他款通用）``); ``共用`` is intentionally excluded here
    # because phrases like ``不属于共用款号`` are descriptive notes.
    common_scope = any(word in text for word in ("通用", "共同", "所有", "全部"))
    if common_scope:
        refs = [
            found.group(1)
            for found in STYLE_PATTERN.finditer(text)
            if not found.group(1).startswith("BOM")
        ]
        deduped = list(dict.fromkeys(refs))
        return deduped, set(), set(deduped)
    styles: list[str] = []
    exclusive: set[str] = set()
    leading = len(text) - len(text.lstrip())
    label_scoped = row_label
    for found in STYLE_PATTERN.finditer(text):
        style = found.group(1)
        if style.startswith("BOM"):
            continue
        if style not in styles:
            styles.append(style)
        before = text[:found.start()]
        after = text[found.end():]
        negated = bool(
            NEGATED_EXCLUSIVE_CONTEXT.search(before)
            or NEGATED_EXCLUSIVE_ANYWHERE.search(text)
        )
        if not negated and (
            EXCLUSIVE_STATUS_AFTER.match(after) or _exclusive_marker_before(before)
        ):
            exclusive.add(style)
        elif label_scoped and found.start() == leading:
            remainder = after.strip()
            if (
                remainder
                and not any(word in remainder for word in COMMON_SCOPE_WORDS)
                and not NEGATED_EXCLUSIVE_START.match(remainder)
            ):
                exclusive.add(style)
        label_scoped = False
    return styles, exclusive, set(styles)


def _exclusive_marker_before(before: str) -> bool:
    """Whether an exclusive marker ends before the style, ignoring negations.

    ``不适用于YSW409`` / ``不仅限YSW409`` must not be read as an exclusive
    attribution. A negated wording is treated like an ordinary reference and
    remains in the conservative retained list instead of triggering deletion.
    """
    for marker in EXCLUSIVE_STATUS_BEFORE.finditer(before):
        if not NEGATED_EXCLUSIVE_CONTEXT.search(before[:marker.start()]):
            return True
    return False


def _row_audit_text(cells: Sequence[str]) -> str:
    return " | ".join(str(cell) for cell in cells if str(cell).strip())


def build_style_variant(extracted: ExtractedSheet, style_no: str) -> ExtractedSheet:
    """Build the per-style extraction of a shared size-sheet grid.

    Single-style sources are returned unchanged (legacy rows and contract are
    byte-identical). For an explicitly shared sheet each style gets its own
    content: rows clearly exclusive to another style are removed, rows with an
    uncertain or multi-style attribution are conservatively retained and
    audited, the 款号 header field is rewritten to the target style, and the
    per-style rows/cells/hash are recomputed. The original boundary row number
    and deletion/override metadata are retained so the writer can perform the
    same edits on the target copy and verify readback per style.
    """
    declared = list(dict.fromkeys(extracted.style_nos or [extracted.style_no]))
    if style_no not in declared:
        raise ValueError(
            f"Style {style_no} is not declared by shared size sheet: {', '.join(declared)}"
        )
    if len(declared) <= 1:
        if style_no == extracted.style_no:
            return extracted
        return replace(extracted, style_no=style_no)

    source_rows = [
        [str(value) for value in row] for row in extracted.rows
    ]
    width = max((len(row) for row in source_rows), default=0)
    if width == 0:
        raise ValueError("Extracted range is empty")
    for row in source_rows:
        row.extend([""] * (width - len(row)))

    metadata_cells: set[tuple[int, int]] = set()
    title_cells: set[tuple[int, int]] = set()
    for row_number in range(1, min(len(source_rows), STYLE_HEADER_ROW_LIMIT) + 1):
        for column_index, value in enumerate(source_rows[row_number - 1], start=1):
            # Only cells that actually declare the shared style list are
            # metadata; prose containing 尺寸表/尺码表 is not protected and
            # cannot suppress ordinary content filtering.
            if value.strip() and _declared_style_numbers_in_cell(value):
                metadata_cells.add((row_number, column_index))
                title_cells.add((row_number, column_index))
    style_fields, style_field_warnings, style_field_cells = _header_style_fields(
        source_rows, width
    )
    metadata_cells.update(style_field_cells)
    metadata_rows = {row_number for row_number, _ in metadata_cells}
    def field_cells_for_row(row_number: int) -> set[tuple[int, int]]:
        return {
            (row, column) for row, column, _ in style_fields if row == row_number
        }
    original_overrides: dict[tuple[int, int], str] = {}
    style_field_status = "not_found" if not style_fields else "already_target"
    unresolved_data: list[tuple[int, int]] = []
    for row_number, column_index, field_styles in style_fields:
        coord = f"{column_name(column_index)}{row_number}"
        if any(style not in declared for style in field_styles):
            warning = (
                f"款号字段 {coord} 含未在本页声明的款号：{'、'.join(field_styles)}，请人工确认"
            )
            style_field_warnings.append(warning)
            unresolved_data.append((row_number, column_index))
            continue
        source_value = source_rows[row_number - 1][column_index - 1].strip()
        if style_no not in field_styles:
            original_overrides[(row_number, column_index)] = style_no
            style_field_status = "rewritten"
        elif source_value != style_no:
            original_overrides[(row_number, column_index)] = style_no
            style_field_status = "rewritten"
        elif not original_overrides and style_field_status != "rewritten":
            style_field_status = "already_target"
    if unresolved_data or style_field_warnings:
        style_field_status = "unresolved"
        unresolved_data.extend(original_overrides)
        original_overrides = {}

    filtered_rows: list[StyleRowDecision] = []
    retained_mentions: list[StyleRowDecision] = []
    deleted_rows: list[int] = []
    for row_number, cells in enumerate(source_rows, start=1):
        first_nonempty = next(
            (index for index, value in enumerate(cells, start=1) if value.strip()),
            None,
        )
        row_styles: list[str] = []
        exclusive_styles: set[str] = set()
        cell_styles: set[str] = set()
        for column_index, value in enumerate(cells, start=1):
            refs, exclusive, owns = _style_references_in_cell(
                value,
                row_label=column_index == first_nonempty
                and (row_number, column_index) not in metadata_cells,
            )
            for style in refs:
                if style not in row_styles:
                    row_styles.append(style)
            exclusive_styles.update(exclusive)
            cell_styles.update(owns)
        audit_text = _row_audit_text(cells)
        if not row_styles:
            continue
        if row_number in metadata_rows:
            other_styles = [style for style in row_styles if style != style_no]
            # A pure shared-title cell naming all declared styles is the normal
            # header, not a suspicious other-style mention; no audit noise.
            pure_title = (
                not exclusive_styles
                and all(
                    (row_number, column_index) in title_cells
                    or (row_number, column_index) in field_cells_for_row(row_number)
                    or (row_number, column_index) in metadata_cells
                    for column_index, value in enumerate(cells, start=1)
                    if value.strip()
                )
                and any(
                    (row_number, column_index) in title_cells
                    or (row_number, column_index) in field_cells_for_row(row_number)
                    for column_index in range(1, min(3, len(cells)) + 1)
                )
            )
            if pure_title or (not other_styles and not exclusive_styles):
                continue
            retained_mentions.append(
                StyleRowDecision(
                    row_number=row_number,
                    text=audit_text,
                    styles=list(row_styles),
                    reason=(
                        "表头元数据行含其他款号引用，整行保守保留不参与按款过滤"
                        if not exclusive_styles
                        else "表头元数据行含他款专属字样，整行保守保留待确认"
                    ),
                )
            )
            continue
        if exclusive_styles and cell_styles == exclusive_styles and len(exclusive_styles) == 1:
            only_style = next(iter(exclusive_styles))
            if only_style == style_no:
                # The target style's own exclusive row stays untouched.
                continue
            deleted_rows.append(row_number)
            filtered_rows.append(
                StyleRowDecision(
                    row_number=row_number,
                    text=audit_text,
                    styles=list(row_styles),
                    reason=f"仅属于他款 {only_style} 的专属行，按目标款 {style_no} 过滤",
                )
            )
            continue
        if exclusive_styles:
            reason = (
                "同时涉及多款或专属款号与其他款号引用混用，无法确认仅属他款，"
                "保守保留待确认"
            )
        else:
            reason = "含款号引用但无明确专属标记，归属不明，保守保留待确认"
        retained_mentions.append(
            StyleRowDecision(
                row_number=row_number,
                text=audit_text,
                styles=list(row_styles),
                reason=reason,
            )
        )

    deleted_set = set(deleted_rows)
    row_map: dict[int, int] = {}
    kept_rows: list[list[str]] = []
    for row_number, cells in enumerate(source_rows, start=1):
        if row_number in deleted_set:
            continue
        row_map[row_number] = len(kept_rows) + 1
        kept_rows.append(list(cells))

    cell_overrides: dict[str, str] = {}
    for (original_row, column_index), value in original_overrides.items():
        if original_row not in row_map:
            raise ValueError("Header 款号 field override falls in a filtered row")
        new_row = row_map[original_row]
        if kept_rows[new_row - 1][column_index - 1] == value:
            continue
        kept_rows[new_row - 1][column_index - 1] = value
        cell_overrides[f"{column_name(column_index)}{new_row}"] = value

    cells_by_coordinate: dict[str, str] = {}
    for row_number, cells in enumerate(kept_rows, start=1):
        for column_index, value in enumerate(cells, start=1):
            if value != "":
                cells_by_coordinate[f"{column_name(column_index)}{row_number}"] = value
    copy_range = f"A1:{column_name(width)}{len(kept_rows)}"
    canonical: dict = {
        "range": copy_range,
        "cells": sorted(cells_by_coordinate.items()),
        "style_nos": declared,
        "style_no": style_no,
    }
    if extracted.companion is not None:
        canonical["companion"] = {
            "title": extracted.companion.title,
            "snapshot": extracted.companion.content_hash,
        }
    if extracted.extra_sheets:
        canonical["extra_sheets"] = [
            {"title": sheet.title, "snapshot": sheet.content_hash}
            for sheet in extracted.extra_sheets
        ]
    content_hash = _content_hash(canonical)
    return ExtractedSheet(
        alias=extracted.alias,
        style_no=style_no,
        boundary_row=extracted.boundary_row,
        copy_range=copy_range,
        used_range=copy_range,
        rows=kept_rows,
        cells=cells_by_coordinate,
        revision=extracted.revision,
        merged_cells_count=extracted.merged_cells_count,
        image_count=extracted.image_count,
        content_hash=content_hash,
        companion=extracted.companion,
        extra_sheets=list(extracted.extra_sheets),
        style_nos=declared,
        filtered_rows=filtered_rows,
        retained_style_mentions=retained_mentions,
        deleted_source_rows=sorted(deleted_rows),
        cell_overrides=cell_overrides,
        style_field_cells=[
            f"{column_name(column)}{row}" for row, column, _ in style_fields
        ],
        style_field_status=style_field_status,
        style_field_warning="；".join(style_field_warnings),
    )

from __future__ import annotations

from collections import deque
from pathlib import Path
import re
import tempfile
from typing import Any

from .config import AppConfig
from .extraction import (
    COMPANION_SHEET_TITLE,
    build_extracted_sheet,
    column_name,
    find_boundary_row,
    normalize_label,
    normalize_style,
    parse_annotated_csv,
    read_compact_grid,
    resolve_tied_candidates_by_source_style,
)
from .lark_cli import ReadOnlyLarkCLI
from .models import (
    NON_SIZE_WORKBOOK_REASON,
    CompanionSheet,
    DriveItem,
    ExtractedSheet,
    NonSizeWorkbookError,
    ResponsiblePerson,
    SheetMeta,
)
from .sheet_selection import (
    SheetSelectionError,
    contains_dimensions_keyword,
    contains_size_chart_keyword,
    select_preferred_sheet,
)
from .xlsx_reader import read_xlsx_size_sheet


class FeishuReader:
    def __init__(self, config: AppConfig, cli: ReadOnlyLarkCLI) -> None:
        self.config = config
        self.cli = cli

    def inventory(self) -> tuple[list[DriveItem], list[DriveItem]]:
        included_by_token: dict[str, tuple[DriveItem, bool]] = {}
        excluded: list[DriveItem] = []
        patterns = [re.compile(value) for value in self.config.source.excluded_name_patterns]
        season_folders = dict(self.config.source.season_folder_tokens)
        if self.config.source.discover_seasons:
            season_patterns = [
                re.compile(value, re.IGNORECASE)
                for value in self.config.source.season_name_patterns
            ]
            for raw in self.cli.list_folder(self.config.source.root_folder_token):
                name = str(raw.get("name", ""))
                if raw.get("type") != "folder":
                    continue
                if any(pattern.fullmatch(name) for pattern in season_patterns):
                    season_folders[name] = str(raw["token"])

        for season, season_token in season_folders.items():
            initial_category = season if season in self.config.source.allowed_categories else ""
            queue: deque[tuple[str, str, str]] = deque(
                [(season_token, season, initial_category)]
            )
            visited: set[str] = set()
            while queue:
                folder_token, path, category = queue.popleft()
                if folder_token in visited:
                    continue
                visited.add(folder_token)
                for raw in self.cli.list_folder(folder_token):
                    item_path = f"{path}/{raw.get('name', '')}"
                    item_type = str(raw.get("type", ""))
                    token = str(raw.get("token", ""))
                    is_shortcut = item_type == "shortcut"
                    if is_shortcut:
                        shortcut = raw.get("shortcut_info") or {}
                        item_type = str(shortcut.get("target_type", ""))
                        token = str(shortcut.get("target_token", ""))
                    next_category = category
                    if not category and raw.get("name") in self.config.source.allowed_categories:
                        next_category = str(raw["name"])
                    if item_type == "folder":
                        if category or raw.get("name") in self.config.source.allowed_categories:
                            queue.append((str(raw["token"]), item_path, next_category))
                        continue
                    if not next_category:
                        continue
                    item = DriveItem(
                        token=token,
                        name=str(raw.get("name", "")),
                        item_type=item_type,
                        url=str(raw.get("url", "")),
                        parent_token=str(raw.get("parent_token", folder_token)),
                        path=item_path,
                        season=season,
                        category=next_category,
                        created_time=str(raw.get("created_time", "")),
                        modified_time=str(raw.get("modified_time", "")),
                        owner_id=str(raw.get("owner_id", "")),
                    )
                    if any(pattern.search(item.name) for pattern in patterns):
                        excluded.append(item)
                    elif item.item_type == "sheet" or (
                        item.item_type == "file"
                        and Path(item.name).suffix.lower()
                        in self.config.source.accepted_file_extensions
                    ):
                        previous = included_by_token.get(item.token)
                        if previous is None or (previous[1] and not is_shortcut):
                            included_by_token[item.token] = (item, is_shortcut)
        included = [value[0] for value in included_by_token.values()]
        included.sort(key=lambda item: (item.season, item.category, item.name, item.token))
        return included, excluded

    def department_mapping(self) -> dict[str, list[str]]:
        base = self.config.department_base
        fields = [base.style_field, base.department_field]

        def read_table(table_id: str, view_id: str) -> dict[str, list[str]]:
            rows = self.cli.list_base_records(base.base_token, table_id, view_id, fields)
            table_result: dict[str, list[str]] = {}
            for row in rows:
                if len(row) < 2:
                    continue
                style = normalize_style(row[0])
                raw_departments = row[1]
                if isinstance(raw_departments, list):
                    departments = [str(value).strip() for value in raw_departments if str(value).strip()]
                elif raw_departments:
                    departments = [str(raw_departments).strip()]
                else:
                    departments = []
                if style:
                    table_result.setdefault(style, []).extend(departments)
            return table_result

        # The main table remains authoritative. Supplementary tables only fill
        # styles that are absent from the main table or have no department there.
        result = read_table(base.table_id, base.view_id)
        for table in getattr(base, "supplementary_tables", ()):
            supplementary = read_table(table.table_id, table.view_id)
            for style, departments in supplementary.items():
                if not result.get(style):
                    result[style] = departments
        return result

    def responsible_mapping(self) -> dict[str, list[ResponsiblePerson]]:
        base = self.config.department_base
        fields = [
            base.responsible_mapping_department_field,
            base.responsible_mapping_person_field,
        ]
        rows = self.cli.list_base_records(
            base.base_token,
            base.responsible_mapping_table_id,
            "",
            fields,
        )
        result: dict[str, list[ResponsiblePerson]] = {}
        for row in rows:
            if len(row) < 2 or not row[0]:
                continue
            department = str(row[0]).strip()
            raw_people = row[1] if isinstance(row[1], list) else []
            people: list[ResponsiblePerson] = []
            for raw in raw_people:
                if not isinstance(raw, dict):
                    continue
                open_id = str(raw.get("id") or "").strip()
                name = str(raw.get("name") or "").strip()
                if open_id and name:
                    people.append(ResponsiblePerson(open_id=open_id, name=name))
            if people:
                result[department] = people
        return result

    def operator_mapping(self) -> dict[str, list[ResponsiblePerson]]:
        base = self.config.department_base
        operator_field = getattr(base, "operator_field", "运营")
        fields = [base.style_field, operator_field]
        rows = self.cli.list_base_records(base.base_token, base.table_id, base.view_id, fields)
        result: dict[str, list[ResponsiblePerson]] = {}
        for row in rows:
            if len(row) < 2:
                continue
            style = normalize_style(row[0])
            raw_people = row[1] if isinstance(row[1], list) else []
            people: list[ResponsiblePerson] = []
            for raw in raw_people:
                if not isinstance(raw, dict):
                    continue
                open_id = str(raw.get("id") or "").strip()
                name = str(raw.get("name") or "").strip()
                if open_id and name:
                    people.append(ResponsiblePerson(open_id=open_id, name=name))
            if style and people:
                existing = result.setdefault(style, [])
                known_ids = {person.open_id for person in existing}
                existing.extend(person for person in people if person.open_id not in known_ids)
        return result

    def extract(self, item: DriveItem) -> ExtractedSheet:
        if item.item_type == "sheet":
            return self._extract_online_sheet(item)
        return self._extract_xlsx(item)

    def _extract_online_sheet(self, item: DriveItem) -> ExtractedSheet:
        workbook = self.cli.workbook_info(item.token)
        revision = str(workbook.get("revision", ""))
        sheets = workbook.get("sheets", [])
        sheet_meta, extra_metas, companion_meta = self._discover_retained_sheets(
            item.token, sheets, source_name=item.name
        )
        parsed_rows: list[tuple[int, list[str]]] = []
        boundary_row: int | None = None
        start_row = 1
        chunk_size = 80
        last_column = column_name(sheet_meta.column_count)
        while start_row <= sheet_meta.row_count:
            end_row = min(start_row + chunk_size - 1, sheet_meta.row_count)
            data = self.cli.csv_get(item.token, sheet_meta.sheet_id, f"A{start_row}:{last_column}{end_row}")
            if data.get("has_more"):
                raise ValueError(f"Sheet read was truncated inside range A{start_row}:{last_column}{end_row}")
            page = parse_annotated_csv(str(data.get("annotated_csv", "")))
            parsed_rows.extend(page)
            boundary_row = find_boundary_row(page, self.config.source.boundary_label)
            if boundary_row is not None:
                revision = str(data.get("revision", revision))
                break
            start_row = end_row + 1
        if boundary_row is None:
            raise ValueError(f"Boundary label '{self.config.source.boundary_label}' was not found")
        companion = None
        if companion_meta is not None:
            companion = self._read_companion_sheet(
                item.token, companion_meta, self.config.source.boundary_label
            )
        extras = [
            self._read_extra_sheet(item.token, meta, self.config.source.boundary_label)
            for meta in extra_metas
        ]
        return build_extracted_sheet(
            alias=sheet_meta.title,
            source_name=item.name,
            parsed_rows=parsed_rows,
            boundary_row=boundary_row,
            revision=revision,
            merged_cells_count=sheet_meta.merged_cells_count,
            image_count=sheet_meta.image_count,
            companion=companion,
            extra_sheets=extras,
        )

    def _sheet_metas(self, sheets: list[dict[str, Any]]) -> list[SheetMeta]:
        result: list[SheetMeta] = []
        for index, raw in enumerate(sheets):
            title = str(raw.get("title") or raw.get("sheet_name") or "")
            sheet_id = str(raw.get("sheet_id") or "")
            row_count = int(raw.get("row_count", 0))
            column_count = int(raw.get("column_count", 0))
            if not title or not sheet_id or row_count < 1 or column_count < 1:
                continue
            result.append(
                SheetMeta(
                    sheet_id=sheet_id,
                    title=title,
                    row_count=row_count,
                    column_count=column_count,
                    merged_cells_count=int(raw.get("merged_cells_count", 0)),
                    image_count=int(raw.get("float_image_count", 0)),
                    index=int(raw.get("index", index)),
                )
            )
        return result

    def _find_size_sheet(
        self,
        spreadsheet_token: str,
        sheets: list[dict[str, Any]],
        source_name: str = "",
    ) -> SheetMeta:
        primary, _extras, _companion = self._discover_retained_sheets(
            spreadsheet_token, sheets, source_name=source_name
        )
        return primary

    def _read_header_rows(
        self,
        spreadsheet_token: str,
        meta: SheetMeta,
    ) -> list[tuple[int, list[str]]]:
        """Read only the absolute header rows (1..15) for a tied candidate."""
        header_rows = min(meta.row_count, 15)
        if header_rows < 1:
            return []
        a1_range = f"A1:{column_name(meta.column_count)}{header_rows}"
        data = self.cli.csv_get(spreadsheet_token, meta.sheet_id, a1_range)
        if data.get("has_more"):
            raise ValueError(
                f"Header read of {meta.title!r} was truncated inside range {a1_range}"
            )
        payload = data.get("annotated_csv")
        if not isinstance(payload, str):
            raise ValueError(
                f"Header read of {meta.title!r} in range {a1_range} did not return "
                "an annotated_csv string"
            )
        if payload == "":
            return []
        return parse_annotated_csv(payload)

    def _discover_retained_sheets(
        self,
        spreadsheet_token: str,
        sheets: list[dict[str, Any]],
        source_name: str = "",
    ) -> tuple[SheetMeta, list[SheetMeta], SheetMeta | None]:
        """Pick the primary size tab plus every retained companion tab.

        Primary selection keeps the confirmed candidate rule unchanged: pages
        whose title contains 「尺寸」(all pages when none does) and that hold a
        「裁床要求」boundary row, ranked by ``select_preferred_sheet``. When the
        best rank is tied, a candidate whose explicit header 款号 field matches
        the source file's style is chosen only if exactly one candidate matches;
        zero or multiple matches stay ambiguous and fail for review. Beyond
        the primary, every other tab whose normalized title contains 「尺寸」or
        「尺码」is a size page as well: with a boundary row it is retained and
        cropped at its own 裁床要求 boundary (the exact 「尺码表」 companion keeps
        its companion role, every other one is an extra tab); an extra tab
        without a boundary fails for review instead of being silently deleted
        as an "old size page". A blank exact 「尺码表」 companion with no boundary
        is kept whole by the subsequent grid read; a nonblank one fails closed.
        Several exact 「尺码表」candidates are ambiguous.
        Retained titles must be unique after normalization: the target workbook
        cannot hold duplicate tab names and trimming would be ambiguous.
        """
        metas = self._sheet_metas(sheets)
        boundary = normalize_label(self.config.source.boundary_label)
        boundary_by_sheet: dict[str, bool] = {}

        def has_boundary(meta: SheetMeta) -> bool:
            if meta.sheet_id not in boundary_by_sheet:
                search = self.cli.cells_search(
                    spreadsheet_token,
                    meta.sheet_id,
                    self.config.source.boundary_label,
                )
                matches = search.get("matches", [])
                boundary_by_sheet[meta.sheet_id] = any(
                    normalize_label(match.get("value", "")) == boundary for match in matches
                )
            return boundary_by_sheet[meta.sheet_id]

        named = [meta for meta in metas if contains_dimensions_keyword(meta.title)]
        pool = named if named else metas
        candidates = [meta for meta in pool if has_boundary(meta)]
        if not candidates:
            names = ", ".join(meta.title for meta in metas)
            if named:
                raise ValueError(
                    f"Worksheets containing '尺寸' do not contain boundary label "
                    f"'{self.config.source.boundary_label}'; worksheets: {names}"
                )
            has_size_title = any(
                contains_size_chart_keyword(
                    str(raw.get("title") or raw.get("sheet_name") or "")
                )
                for raw in sheets
            )
            if not has_size_title:
                raise NonSizeWorkbookError(NON_SIZE_WORKBOOK_REASON)
            raise ValueError(
                f"Size worksheet(s) {names} do not contain boundary label "
                f"'{self.config.source.boundary_label}'; worksheets: {names}"
            )
        try:
            primary = select_preferred_sheet(
                candidates,
                title_of=lambda meta: meta.title,
                tie_breaker=lambda tied: resolve_tied_candidates_by_source_style(
                    tied,
                    source_name=source_name,
                    rows_of=lambda meta: self._read_header_rows(spreadsheet_token, meta),
                ),
            )
        except SheetSelectionError as exc:
            raise ValueError(str(exc)) from exc
        companion_meta = self._find_companion_sheet(sheets, primary)

        extras: list[SheetMeta] = []
        boundary_less: list[str] = []
        metas_by_id = {meta.sheet_id: meta for meta in metas}
        # Discovery walks the raw sheet list so a size-titled tab with
        # incomplete metadata fails closed for review instead of silently
        # falling out of the retained set the way it would through filtered
        # metadata alone.
        for raw in sheets:
            sheet_id = str(raw.get("sheet_id") or "")
            title = str(raw.get("title") or raw.get("sheet_name") or "")
            if sheet_id == primary.sheet_id:
                continue
            if companion_meta is not None and sheet_id == companion_meta.sheet_id:
                continue
            if not contains_size_chart_keyword(title):
                continue
            row_count = int(raw.get("row_count", 0))
            column_count = int(raw.get("column_count", 0))
            meta = metas_by_id.get(sheet_id)
            if meta is None or not sheet_id or row_count < 1 or column_count < 1:
                raise ValueError(
                    f"Identified extra size tab {title!r} has incomplete workbook metadata "
                    f"(sheet_id={sheet_id!r}, rows={row_count}, columns={column_count}); "
                    "refusing to guess the extra tab layout"
                )
            if has_boundary(meta):
                extras.append(meta)
            else:
                boundary_less.append(title)
        if boundary_less:
            raise ValueError(
                f"Size worksheet(s) {', '.join(boundary_less)} do not contain boundary label "
                f"'{self.config.source.boundary_label}'; failing for review instead of "
                "silently dropping them"
            )
        # Workbook order keeps the retained-tab list (and therefore the
        # extraction hash and report CSV names) deterministic.
        extras.sort(key=lambda meta: meta.index)
        retained_titles = [normalize_label(primary.title)] + [
            normalize_label(meta.title) for meta in extras
        ]
        if companion_meta is not None:
            retained_titles.append(normalize_label(companion_meta.title))
        duplicates = sorted(
            title for title in set(retained_titles) if retained_titles.count(title) > 1
        )
        if duplicates:
            raise ValueError(
                f"Multiple retained tabs share the normalized title(s): {', '.join(duplicates)}"
            )
        return primary, extras, companion_meta

    def _find_companion_sheet(self, sheets: list[dict[str, Any]], primary: SheetMeta) -> SheetMeta | None:
        """Find the supplemental exact 尺码表 tab from already-read metadata.

        Discovery runs on the raw workbook sheet list before any dimension
        filtering: an identified exact 尺码表 tab must not silently fall back to
        single-tab behavior when its metadata is incomplete. Feishu normally
        reports positive grid counts even for blank tabs, so a matching tab
        with an empty id or non-positive row/column count fails closed for
        review instead of being treated as absent. Discovery makes no extra
        API calls: it only inspects the workbook sheet list fetched by
        ``workbook_info``. The companion exists only when the primary tab
        itself is not the exact 尺码表. Exactly one matching tab is returned,
        even when it has no cell content (it may still carry formatting or
        images and must be kept). Several matching tabs are ambiguous, so
        extraction fails for review instead of silently dropping them while
        claiming a clean single-tab result.
        """
        metas = self._sheet_metas(sheets)
        expected_title = normalize_label(COMPANION_SHEET_TITLE)
        if normalize_label(primary.title) == expected_title:
            return None
        raw_matches = [
            raw
            for raw in sheets
            if str(raw.get("sheet_id") or "") != str(primary.sheet_id)
            and normalize_label(str(raw.get("title") or raw.get("sheet_name") or ""))
            == expected_title
        ]
        if len(raw_matches) > 1:
            names = ", ".join(
                str(raw.get("title") or raw.get("sheet_name") or "") for raw in raw_matches
            )
            raise ValueError(
                f"Expected at most one exact '{COMPANION_SHEET_TITLE}' tab, "
                f"found {len(raw_matches)}: {names}"
            )
        if not raw_matches:
            return None
        raw = raw_matches[0]
        sheet_id = str(raw.get("sheet_id") or "")
        row_count = int(raw.get("row_count", 0))
        column_count = int(raw.get("column_count", 0))
        if not sheet_id or row_count < 1 or column_count < 1:
            raise ValueError(
                f"Identified '{COMPANION_SHEET_TITLE}' tab has incomplete workbook metadata "
                f"(sheet_id={sheet_id!r}, rows={row_count}, columns={column_count}); "
                "refusing to guess the companion layout"
            )
        raw_index = raw.get("index")
        if raw_index is None:
            raw_index = next(
                (position for position, meta in enumerate(metas) if meta.sheet_id == sheet_id),
                len(metas),
            )
        return SheetMeta(
            sheet_id=sheet_id,
            title=str(raw.get("title") or raw.get("sheet_name") or ""),
            row_count=row_count,
            column_count=column_count,
            merged_cells_count=int(raw.get("merged_cells_count", 0)),
            image_count=int(raw.get("float_image_count", 0)),
            index=int(raw_index),
        )

    def _read_companion_sheet(
        self,
        spreadsheet_token: str,
        meta: SheetMeta,
        boundary_label: str,
    ) -> CompanionSheet:
        """Read the exact 尺码表 companion cropped at its own 裁床要求 boundary.

        Rows at and below the boundary are dropped exactly like the primary
        tab; sheet-level merge/image totals cannot be split at the boundary so
        the cropped snapshot leaves them at 0 and out of its hash. A companion
        with no non-whitespace cells and no boundary is kept whole with its
        merge/image totals (nothing below a boundary can leak, and formatting
        or images on the blank tab are preserved); a nonblank companion whose
        grid read never shows the 裁床要求 boundary still fails closed.
        """
        return read_compact_grid(
            fetch_range=lambda a1_range: self.cli.csv_get(spreadsheet_token, meta.sheet_id, a1_range),
            title=meta.title,
            row_count=meta.row_count,
            column_count=meta.column_count,
            description=f"Companion sheet {meta.title!r}",
            merged_cells_count=meta.merged_cells_count,
            image_count=meta.image_count,
            crop_at_boundary_label=boundary_label,
            allow_blank_without_boundary=True,
            sheet_index=meta.index,
        )

    def _read_extra_sheet(
        self,
        spreadsheet_token: str,
        meta: SheetMeta,
        boundary_label: str,
    ) -> CompanionSheet:
        """Read an extra size tab cropped at its own 裁床要求 boundary.

        The tab qualified as a size page through a boundary cell search, so the
        compact grid read must actually contain that boundary row; anything
        else is a read inconsistency and fails closed for review instead of
        keeping a tab whose content could not be verified. Rows at and below
        the first boundary row are dropped (exactly like the primary tab) so
        only the size content above 裁床要求 is retained. Sheet-level merge and
        image totals span the whole tab and cannot be split at the boundary,
        so the cropped snapshot leaves them at 0 and out of its hash.
        """
        return read_compact_grid(
            fetch_range=lambda a1_range: self.cli.csv_get(spreadsheet_token, meta.sheet_id, a1_range),
            title=meta.title,
            row_count=meta.row_count,
            column_count=meta.column_count,
            description=f"Extra size sheet {meta.title!r}",
            merged_cells_count=meta.merged_cells_count,
            image_count=meta.image_count,
            crop_at_boundary_label=boundary_label,
            sheet_index=meta.index,
        )

    def _extract_xlsx(self, item: DriveItem) -> ExtractedSheet:
        safe_name = re.sub(r"[^A-Za-z0-9._-]", "_", item.name) or f"{item.token}.xlsx"
        with tempfile.TemporaryDirectory(prefix="size-sheet-preview-") as temp_dir:
            path = self.cli.download_file(item.token, Path(temp_dir), safe_name)
            return read_xlsx_size_sheet(
                path,
                item.name,
                self.config.source.sheet_aliases,
                self.config.source.boundary_label,
                item.modified_time,
            )

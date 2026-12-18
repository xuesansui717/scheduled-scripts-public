from __future__ import annotations

from dataclasses import asdict, dataclass, field
from typing import Any


NON_SIZE_WORKBOOK_REASON = "非尺寸工艺单：未找到裁床要求边界，且无尺寸/尺码页签"


class NonSizeWorkbookError(ValueError):
    """A workbook with neither a boundary row nor any size-titled sheet.

    These are additive-colour/BOM/grading reference files rather than size
    sheets: the scan marks them as skipped instead of failed for review.
    """


@dataclass(frozen=True)
class DriveItem:
    token: str
    name: str
    item_type: str
    url: str
    parent_token: str
    path: str
    season: str
    category: str
    created_time: str = ""
    modified_time: str = ""
    owner_id: str = ""


@dataclass(frozen=True)
class SheetMeta:
    sheet_id: str
    title: str
    row_count: int
    column_count: int
    merged_cells_count: int = 0
    image_count: int = 0
    index: int = 0


@dataclass
class CompanionSheet:
    """Supplemental retained tab found next to the primary dimensions tab.

    Retained non-primary size tabs (the normalized exact 尺码表 companion and
    extra size tabs) are cropped at their own 裁床要求 boundary
    (``boundary_row`` set). ``rows`` is the scan-time compact snapshot (trailing
    blank rows/columns trimmed; empty, with an empty ``copy_range``, when the
    retained area has no cell content) used to verify the retained tab after
    the whole-workbook copy; ``content_hash`` folds that snapshot into the
    extracted content hash. For a cropped tab the snapshot covers only rows
    before ``boundary_row`` and the sheet-level merge/image totals cannot be
    attributed to the retained rows, so they are stored as 0 and stay out of
    the hash and of the post-write verification. ``boundary_row=None`` means a
    whole-tab snapshot: legacy reports produced before companion cropping, or a
    blank exact 尺码表 companion with no boundary that is kept whole (with its
    merge/image totals) to preserve formatting and images.
    """

    title: str
    copy_range: str
    rows: list[list[str]]
    merged_cells_count: int = 0
    image_count: int = 0
    content_hash: str = ""
    # First 裁床要求 row when this retained tab is cropped above the boundary;
    # None for a whole-tab snapshot (legacy report or blank companion).
    boundary_row: int | None = None
    # Workbook tab index of the source sheet. Used only to order retained
    # tabs deterministically when their titles carry no date/marker; it never
    # enters the content hash.
    index: int = 0


@dataclass
class StyleRowDecision:
    """Audit record for a row considered during per-style shared-grid filtering."""

    row_number: int
    text: str
    styles: list[str] = field(default_factory=list)
    reason: str = ""


@dataclass
class ExtractedSheet:
    alias: str
    style_no: str
    boundary_row: int
    copy_range: str
    used_range: str
    rows: list[list[str]]
    cells: dict[str, str]
    revision: str
    merged_cells_count: int
    image_count: int
    content_hash: str
    companion: CompanionSheet | None = None
    # Additional valid size tabs (页名含「尺寸/尺码」且有「裁床要求」边界行)
    # kept next to the primary tab, each cropped at its own 裁床要求 boundary
    # exactly like the primary tab. Each entry uses the same compact snapshot
    # shape as ``companion``; empty for single-size-page workbooks so legacy
    # hashes and reports stay identical.
    extra_sheets: list[CompanionSheet] = field(default_factory=list)
    # Every style explicitly declared as sharing this size sheet. Single-style
    # workbooks carry just ``style_no``; a shared sheet (e.g. a size tab whose
    # title names three styles) lists them in title order so each style can
    # enter source selection independently. ``style_no`` is the style this
    # preview item belongs to (the 款号-field style when it is part of the
    # declared set, otherwise the first title style); it is not required to
    # equal ``style_nos[0]``.
    style_nos: list[str] = field(default_factory=list)
    # Per-style shared-grid audit/filter metadata. Single-style workbooks keep
    # all lists/dicts empty so legacy rows and hashes remain byte-identical.
    filtered_rows: list[StyleRowDecision] = field(default_factory=list)
    retained_style_mentions: list[StyleRowDecision] = field(default_factory=list)
    deleted_source_rows: list[int] = field(default_factory=list)
    cell_overrides: dict[str, str] = field(default_factory=dict)
    # Per-style 款号 header-field audit. ``style_field_status`` is one of
    # rewritten / already_target / not_found / unresolved; ``unresolved``
    # means the field was found but cannot be safely interpreted, so routing
    # must surface it for human confirmation instead of silently keeping the
    # original (possibly compound/other-style) value.
    style_field_cells: list[str] = field(default_factory=list)
    style_field_status: str = ""
    style_field_warning: str = ""


@dataclass
class CellChange:
    coordinate: str
    old_value: str | None
    new_value: str | None
    change_type: str


@dataclass
class SnapshotDiff:
    added_count: int = 0
    removed_count: int = 0
    changed_count: int = 0
    changes: list[CellChange] = field(default_factory=list)
    old_used_range: str | None = None
    new_used_range: str | None = None
    old_merge_count: int | None = None
    new_merge_count: int | None = None
    old_image_count: int | None = None
    new_image_count: int | None = None


@dataclass(frozen=True)
class ResponsiblePerson:
    open_id: str
    name: str


@dataclass
class ScanItem:
    source: DriveItem
    action: str
    status: str
    extracted: ExtractedSheet | None = None
    department: str = ""
    planned_test_filename: str = ""
    reason: str = ""
    diff: SnapshotDiff | None = None
    duplicate_tokens: list[str] = field(default_factory=list)
    responsible_people: list[ResponsiblePerson] = field(default_factory=list)

    def to_dict(self, include_rows: bool = False) -> dict[str, Any]:
        result = asdict(self)
        if self.extracted and not include_rows:
            result["extracted"].pop("rows", None)
            result["extracted"].pop("cells", None)
            companion_payload = result["extracted"].get("companion")
            if isinstance(companion_payload, dict):
                companion_payload.pop("rows", None)
            for extra_payload in result["extracted"].get("extra_sheets") or []:
                if isinstance(extra_payload, dict):
                    extra_payload.pop("rows", None)
        return result


@dataclass
class ScanRun:
    run_id: str
    started_at: str
    finished_at: str
    items: list[ScanItem]
    inventory_count: int
    excluded_count: int

    def to_dict(self) -> dict[str, Any]:
        counts: dict[str, int] = {}
        for item in self.items:
            counts[item.action] = counts.get(item.action, 0) + 1
        return {
            "run_id": self.run_id,
            "started_at": self.started_at,
            "finished_at": self.finished_at,
            "inventory_count": self.inventory_count,
            "excluded_count": self.excluded_count,
            "action_counts": counts,
            "items": [item.to_dict() for item in self.items],
        }

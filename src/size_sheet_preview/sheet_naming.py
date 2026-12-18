"""Deterministic target tab naming for retained size pages.

Every retained page (the primary dimensions page, the exact 尺码表 companion
and every extra size page) is renamed inside the target workbook.  Versions
follow the source workbook's tab order for every non-primary retained page;
the primary page selected by ``select_preferred_sheet`` is always the last and
highest version.  Version 1.0 is therefore the first non-primary tab and N.0
is the primary tab.

A page date comes from the page title first (NFKC-normalized; ``2026-12-01``,
``2026.1.13``, ``2025/10/15`` and ``2026年12月1日`` are all accepted).  When
the title has no date, one unique explicit date in the page content is used
(a cell next to a label containing ``日期`` or a cell holding a complete
year-month-day).  When both are unavailable, the position decides: version
1.0 uses the source file creation date, the last/primary version uses the
source file modification date, and middle versions carry no date.  Missing or
unparsable metadata leaves that position undated; naming never blocks on it.

The target name is ``尺寸表{version}-{YYYY.MM.DD}`` when the page has a date
(Feishu tab names reject ``/``) and ``尺寸表{version}`` when it does not.
The whole style keeps its source tab names only when the evidence itself
contradicts the tab order: two confirmed non-primary dates are inverted
relative to their tabs, a non-primary date is later than the confirmed primary
date, or a middle date is later than the primary's modification-date fallback.
Content still syncs and is cropped exactly as before.
``naming_uncertainty_records`` turns that assessment into the structured
"待确认" list consumed by the report.

The naming plan is derived on the write side only.  Page titles do not enter
the extraction content hash, so naming never flips a scan into an update.
"""

from __future__ import annotations

from dataclasses import dataclass, replace
from datetime import date, datetime, timezone
import re
import unicodedata
from typing import Any, Mapping, Sequence
from zoneinfo import ZoneInfo

from .sheet_selection import normalize_sheet_title


DEFAULT_TIMEZONE = "Asia/Shanghai"

# A date must carry year + month + day; a year/month pair alone is not enough.
# The negative lookahead stops a longer digit run (e.g. "2026-12-011") from
# being read as a date.
DATE_PATTERN = re.compile(
    r"(?<!\d)(20\d{2})\s*[年./-]\s*(\d{1,2})\s*[月./-]\s*(\d{1,2})(?!\d)"
)
TITLE_DATE_PATTERN = DATE_PATTERN

CONTENT_DATE_LABEL = "日期"

ROLE_PRIMARY = "primary"
ROLE_COMPANION = "companion"
ROLE_EXTRA = "extra"

ROLE_LABELS = {
    ROLE_PRIMARY: "主表",
    ROLE_COMPANION: "伴随页",
    ROLE_EXTRA: "额外页",
}


@dataclass(frozen=True)
class PlannedSheet:
    """One retained page and the target tab name planned for it."""

    role: str
    source_title: str
    target_title: str
    version: str
    sheet_date: date | None
    index: int


@dataclass(frozen=True)
class SheetNamePlan:
    """Retained pages in target tab order (version 1.0 first)."""

    pages: tuple[PlannedSheet, ...]

    @property
    def target_titles(self) -> tuple[str, ...]:
        return tuple(page.target_title for page in self.pages)

    def page_for_role(self, role: str, source_title: str | None = None) -> PlannedSheet:
        for page in self.pages:
            if page.role != role:
                continue
            if source_title is None or normalize_sheet_title(page.source_title) == normalize_sheet_title(source_title):
                return page
        raise KeyError(f"No planned {role} page for {source_title!r}")

    def target_title_for(self, source_title: object) -> str | None:
        key = normalize_sheet_title(source_title)
        for page in self.pages:
            if normalize_sheet_title(page.source_title) == key:
                return page.target_title
        return None


@dataclass(frozen=True)
class ContentDateResult:
    """Dates found in one page's retained content."""

    page_date: date | None
    raw_dates: tuple[str, ...]
    reason: str


@dataclass(frozen=True)
class NamingPage:
    """One retained page plus the date evidence gathered for it."""

    role: str
    source_title: str
    index: int
    title_date: date | None
    content_date: date | None
    content_raw_dates: tuple[str, ...]
    content_reason: str
    # A date confirmed by the page itself (title or content).  Only these
    # values participate in the contradiction checks; the positional fallback
    # below never creates a "confirmed" date.
    confirmed_date: date | None
    confirmed_source: str
    # Final date used in the target name: confirmed date first, then the
    # position fallback (source creation, source modification, or none).
    page_date: date | None
    date_source: str

    @property
    def role_label(self) -> str:
        return ROLE_LABELS.get(self.role, self.role)


@dataclass(frozen=True)
class NamingUncertainty:
    page: NamingPage
    reason: str


@dataclass(frozen=True)
class NamingAssessment:
    """Whole-style naming decision: a plan only when every page is certain."""

    style_no: str
    pages: tuple[NamingPage, ...]
    plan: SheetNamePlan | None
    uncertainties: tuple[NamingUncertainty, ...]

    @property
    def is_certain(self) -> bool:
        return self.plan is not None


def parse_title_date(title: object) -> date | None:
    """First valid year+month+day found in a tab title, else ``None``."""
    text = normalize_sheet_title(title)
    for match in DATE_PATTERN.finditer(text):
        try:
            return date(int(match.group(1)), int(match.group(2)), int(match.group(3)))
        except ValueError:
            continue
    return None


def parse_metadata_date(
    value: object,
    *,
    timezone_name: str = DEFAULT_TIMEZONE,
) -> date | None:
    """Beijing calendar date from Drive metadata (epoch s/ms or ISO text).

    Feeds the positional date fallback in naming (first version creation,
    last version modification) and the "clue" fields of an uncertainty
    record.
    """
    text = str(value or "").strip()
    if not text:
        return None
    if text.isdigit():
        number = int(text)
        if number >= 10**12:
            seconds = number / 1000
        elif number >= 10**8:
            seconds = number
        else:
            return None
        try:
            return datetime.fromtimestamp(seconds, tz=timezone.utc).astimezone(
                ZoneInfo(timezone_name)
            ).date()
        except (OverflowError, OSError, ValueError):
            return None
    try:
        parsed = datetime.fromisoformat(text.replace("Z", "+00:00"))
    except ValueError:
        match = re.match(r"^\s*(\d{4})[-/](\d{1,2})[-/](\d{1,2})", text)
        if not match:
            return None
        try:
            return date(int(match.group(1)), int(match.group(2)), int(match.group(3)))
        except ValueError:
            return None
    if parsed.tzinfo is not None:
        parsed = parsed.astimezone(ZoneInfo(timezone_name))
    return parsed.date()


def _all_dates(text: object) -> list[tuple[date, str]]:
    normalized = unicodedata.normalize("NFKC", str(text or ""))
    found: list[tuple[date, str]] = []
    for match in DATE_PATTERN.finditer(normalized):
        try:
            found.append(
                (
                    date(int(match.group(1)), int(match.group(2)), int(match.group(3))),
                    match.group(0).strip(),
                )
            )
        except ValueError:
            continue
    return found


def _labeled_dates(
    label_text: str,
    rows: Sequence[Sequence[object]],
    row_index: int,
    column_index: int,
) -> list[tuple[date, str]]:
    """Date values belonging to a ``日期`` label cell.

    Look at the label cell itself first, then a few cells to its right, then
    the cell directly below.  The first candidate that holds a complete date
    wins; a label with no date nearby yields an empty list.
    """
    row = list(rows[row_index])
    candidates = [label_text]
    for offset in range(1, 4):
        position = column_index + offset
        if position >= len(row):
            break
        candidates.append(str(row[position] or ""))
    if row_index + 1 < len(rows):
        below = list(rows[row_index + 1])
        if column_index < len(below):
            candidates.append(str(below[column_index] or ""))
    for candidate in candidates:
        found = _all_dates(candidate)
        if found:
            return found
    return []


def extract_content_date(rows: Sequence[Sequence[object]] | None) -> ContentDateResult:
    """Explicit date from a retained page's cells, or a precise reason why not.

    Labelled dates outrank unlabelled ones.  Several different labelled dates
    (e.g. 制单日期 and 修改日期 disagreeing) are contradictory, as are several
    different unlabelled dates; neither is guessed at.
    """
    labeled: list[tuple[date, str]] = []
    unlabeled: list[tuple[date, str]] = []
    for row_index, raw_row in enumerate(rows or ()):
        row = list(raw_row)
        for column_index, value in enumerate(row):
            text = unicodedata.normalize("NFKC", str(value or ""))
            if not text.strip():
                continue
            if CONTENT_DATE_LABEL in re.sub(r"\s+", "", text):
                labeled.extend(_labeled_dates(text, rows or (), row_index, column_index))
                continue
            unlabeled.extend(_all_dates(text))
    values = labeled or unlabeled
    distinct = {page_date for page_date, _ in values}
    raw_dates = tuple(dict.fromkeys(raw for _, raw in values))
    if len(distinct) == 1:
        return ContentDateResult(next(iter(distinct)), raw_dates, "")
    if len(distinct) > 1:
        return ContentDateResult(
            None,
            raw_dates,
            f"页内多处日期矛盾（{'、'.join(raw_dates)}）",
        )
    return ContentDateResult(None, (), "无任何日期")


def _int_index(raw: Any, fallback: int) -> int:
    try:
        return int(raw)
    except (TypeError, ValueError):
        return fallback


def _rows_for_title(
    page_rows: Mapping[str, Sequence[Sequence[object]]] | None,
    title: str,
) -> Sequence[Sequence[object]]:
    if not page_rows:
        return ()
    key = normalize_sheet_title(title)
    for candidate, rows in page_rows.items():
        if normalize_sheet_title(candidate) == key:
            return rows
    return ()


def _build_page(
    role: str,
    source_title: str,
    index: int,
    page_rows: Mapping[str, Sequence[Sequence[object]]] | None,
) -> NamingPage:
    title_date = parse_title_date(source_title)
    if title_date is not None:
        content = ContentDateResult(None, (), "")
        confirmed_date = title_date
        confirmed_source = "title"
    else:
        content = extract_content_date(_rows_for_title(page_rows, source_title))
        confirmed_date = content.page_date
        confirmed_source = "content" if confirmed_date is not None else ""
    return NamingPage(
        role=role,
        source_title=source_title,
        index=index,
        title_date=title_date,
        content_date=content.page_date,
        content_raw_dates=content.raw_dates,
        content_reason=content.reason,
        confirmed_date=confirmed_date,
        confirmed_source=confirmed_source,
        page_date=confirmed_date,
        date_source=confirmed_source,
    )


def assess_sheet_naming(
    extracted: Mapping[str, Any],
    *,
    page_rows: Mapping[str, Sequence[Sequence[object]]] | None = None,
    created_time: object = "",
    modified_time: object = "",
    timezone_name: str = DEFAULT_TIMEZONE,
) -> NamingAssessment:
    """Decide whether the whole style can be renamed, or list every problem page.

    ``page_rows`` maps each retained page's source title to its retained grid
    (primary cropped above 裁床要求, extra tabs cropped at their own boundary,
    companion whole).  Missing rows simply mean no content date is available.
    ``created_time``/``modified_time`` are the source Drive timestamps; they
    fill only the positional fallback for the first and last versions and
    never override a page-confirmed date.
    """
    created_date = parse_metadata_date(created_time, timezone_name=timezone_name)
    modified_date = parse_metadata_date(modified_time, timezone_name=timezone_name)
    primary_title = str(extracted.get("alias") or "")
    if not primary_title:
        raise ValueError("Cannot name target tabs without a primary sheet title")
    companion = extracted.get("companion") or None
    extras = list(extracted.get("extra_sheets") or [])
    style_no = str(extracted.get("style_no") or "")

    pages: list[NamingPage] = [
        _build_page(ROLE_PRIMARY, primary_title, 0, page_rows)
    ]
    for position, extra in enumerate(extras):
        pages.append(
            _build_page(
                ROLE_EXTRA,
                str(extra.get("title") or ""),
                _int_index(extra.get("index"), position),
                page_rows,
            )
        )
    if companion:
        pages.append(
            _build_page(
                ROLE_COMPANION,
                str(companion.get("title") or ""),
                _int_index(companion.get("index"), len(extras)),
                page_rows,
            )
        )

    primary = pages[0]
    non_primary = sorted(
        (page for page in pages if page.role != ROLE_PRIMARY),
        key=lambda page: page.index,
    )
    ordered = [*non_primary, primary]

    resolved: list[NamingPage] = []
    for position, page in enumerate(ordered):
        if page.confirmed_date is not None:
            page_date = page.confirmed_date
            date_source = page.confirmed_source
        elif position == 0 and len(ordered) > 1:
            page_date = created_date
            date_source = "created" if created_date is not None else ""
        elif position == len(ordered) - 1:
            page_date = modified_date
            date_source = "modified" if modified_date is not None else ""
        else:
            page_date = None
            date_source = ""
        resolved.append(
            replace(page, page_date=page_date, date_source=date_source)
        )
    ordered = resolved
    primary = ordered[-1]
    non_primary = ordered[:-1]

    reasons: dict[int, list[str]] = {}

    def note(page: NamingPage, reason: str) -> None:
        reasons.setdefault(id(page), []).append(reason)

    # Only page-confirmed dates can contradict the tab order.  A positional
    # fallback is deliberately not treated as evidence.
    dated_non_primary = [
        page for page in non_primary if page.confirmed_date is not None
    ]
    involved: list[NamingPage] = []
    involved_ids: set[int] = set()
    for offset, left in enumerate(dated_non_primary):
        assert left.confirmed_date is not None
        for right in dated_non_primary[offset + 1:]:
            assert right.confirmed_date is not None
            if left.confirmed_date > right.confirmed_date:
                for page in (left, right):
                    if id(page) not in involved_ids:
                        involved_ids.add(id(page))
                        involved.append(page)
    if involved:
        sequence = "、".join(
            f"「{page.source_title}」{page.confirmed_date:%Y/%m/%d}"
            for page in dated_non_primary
        )
        reason = f"页签顺序与确认日期先后矛盾（{sequence}）"
        for page in involved:
            note(page, reason)

    if primary.confirmed_date is not None:
        for page in non_primary:
            if (
                page.confirmed_date is not None
                and page.confirmed_date > primary.confirmed_date
            ):
                note(
                    page,
                    f"确认日期 {page.confirmed_date:%Y/%m/%d} 晚于主表确认日期 "
                    f"{primary.confirmed_date:%Y/%m/%d}，无法判断版本",
                )
    elif modified_date is not None:
        for position, page in enumerate(ordered):
            if page.role == ROLE_PRIMARY or position == 0:
                continue
            if (
                page.confirmed_date is not None
                and page.confirmed_date > modified_date
            ):
                note(
                    page,
                    f"确认日期 {page.confirmed_date:%Y/%m/%d} 晚于主表修改日期兜底值 "
                    f"{modified_date:%Y/%m/%d}，无法判断版本",
                )

    if reasons:
        return _uncertain_assessment(style_no, ordered, reasons)

    planned: list[PlannedSheet] = []
    for position, page in enumerate(ordered):
        version = f"{position + 1}.0"
        if page.page_date is None:
            target_title = f"尺寸表{version}"
        else:
            target_title = f"尺寸表{version}-{page.page_date:%Y.%m.%d}"
        planned.append(
            PlannedSheet(
                role=page.role,
                source_title=page.source_title,
                target_title=target_title,
                version=version,
                sheet_date=page.page_date,
                index=page.index,
            )
        )
    return NamingAssessment(
        style_no=style_no,
        pages=tuple(ordered),
        plan=SheetNamePlan(tuple(planned)),
        uncertainties=(),
    )


def _uncertain_assessment(
    style_no: str,
    pages: list[NamingPage],
    reasons: dict[int, list[str]],
) -> NamingAssessment:
    position = {id(page): index for index, page in enumerate(pages)}
    uncertainties = tuple(
        NamingUncertainty(page, "；".join(reasons[id(page)]))
        for page in sorted(pages, key=lambda item: position[id(item)])
        if id(page) in reasons
    )
    return NamingAssessment(
        style_no=style_no,
        pages=tuple(pages),
        plan=None,
        uncertainties=uncertainties,
    )


def naming_uncertainty_records(
    assessment: NamingAssessment,
    *,
    source_token: object,
    created_time: object = "",
    modified_time: object = "",
    timezone_name: str = DEFAULT_TIMEZONE,
) -> list[dict[str, Any]]:
    """Structured "待确认" rows for every problem page of one style.

    Field names are English snake_case so the list can be pushed to a Feishu
    Base table unchanged.  Source timestamps are positional fallbacks when a
    page has no confirmed date, and are also emitted as clues.
    """
    created = parse_metadata_date(created_time, timezone_name=timezone_name)
    modified = parse_metadata_date(modified_time, timezone_name=timezone_name)
    records: list[dict[str, Any]] = []
    for issue in assessment.uncertainties:
        page = issue.page
        records.append(
            {
                "style_no": assessment.style_no,
                "source_token": str(source_token or ""),
                "source_sheet": page.source_title,
                "role": page.role_label,
                "uncertainty_reason": issue.reason,
                "clues": {
                    "sheet_title": page.source_title,
                    "content_dates": list(page.content_raw_dates),
                    "source_created_date": _date_clue(created, created_time),
                    "source_modified_date": _date_clue(modified, modified_time),
                },
                "suggestion": _suggestion(issue.reason),
                "status": "待确认",
            }
        )
    return records


def _date_clue(parsed: date | None, raw: object) -> str:
    if parsed is not None:
        return f"{parsed:%Y/%m/%d}"
    return str(raw or "")


def _suggestion(reason: str) -> str:
    if "页签顺序与确认日期先后矛盾" in reason:
        return "页签顺序与确认日期先后矛盾，请人工确认版本顺序"
    if "主表修改日期兜底" in reason:
        return "确认日期晚于主表修改日期兜底值，请人工确认版本顺序"
    if "晚于主表确认日期" in reason:
        return "该页确认日期晚于主表，请人工确认主表是否仍为最新版本"
    return "请人工确认页签日期与版本后命名"

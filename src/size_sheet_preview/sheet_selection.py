from __future__ import annotations

from dataclasses import dataclass
from datetime import date
import re
import unicodedata
from typing import Callable, Iterable, TypeVar


T = TypeVar("T")

DATE_PATTERN = re.compile(
    r"(?<!\d)(20\d{2})\s*[年./-]\s*(\d{1,2})(?:\s*[月./-]\s*(\d{1,2}))?"
)
POSITIVE_MARKERS = ("退改后", "最新", "更新", "退改", "优化", "修改", "增加")
OBSOLETE_MARKERS = ("退改前", "无需参考", "资料保留", "旧", "历史", "作废")
FIRST_ORDER_MARKERS = ("首单",)


class SheetSelectionError(ValueError):
    pass


@dataclass(frozen=True)
class RankedSheet:
    value: object
    title: str
    rank: tuple[int, int, int, int, int]


def normalize_sheet_title(value: object) -> str:
    text = unicodedata.normalize("NFKC", str(value or ""))
    return re.sub(r"\s+", "", text)


def contains_dimensions_keyword(title: object) -> bool:
    return "尺寸" in normalize_sheet_title(title)


def contains_size_chart_keyword(title: object) -> bool:
    """A tab that looks like a size page: normalized title contains
    「尺寸」or「尺码」(尺寸&工艺/尺码表/尺寸表 style titles all match)."""
    normalized = normalize_sheet_title(title)
    return "尺寸" in normalized or "尺码" in normalized


def _date_key(title: str) -> int:
    matches: list[date] = []
    for raw_year, raw_month, raw_day in DATE_PATTERN.findall(title):
        try:
            matches.append(date(int(raw_year), int(raw_month), int(raw_day or 1)))
        except ValueError:
            continue
    return max((value.toordinal() for value in matches), default=0)


def _rank(title: str) -> tuple[int, int, int, int, int]:
    normalized = normalize_sheet_title(title)
    # 最后4位是"更新尺寸"的表优先级最高
    is_latest_size_sheet = 1 if normalized.endswith("更新尺寸") else 0
    is_current = 0 if any(marker in normalized for marker in OBSOLETE_MARKERS) else 1
    update_score = sum(marker in normalized for marker in POSITIVE_MARKERS)
    is_not_first_order = 0 if any(marker in normalized for marker in FIRST_ORDER_MARKERS) else 1
    return is_latest_size_sheet, is_current, update_score, _date_key(normalized), is_not_first_order


def select_preferred_sheet(
    candidates: Iterable[T],
    *,
    title_of,
    tie_breaker: Callable[[list[T]], T | None] | None = None,
) -> T:
    ranked = [
        RankedSheet(value=candidate, title=str(title_of(candidate)), rank=_rank(str(title_of(candidate))))
        for candidate in candidates
    ]
    if not ranked:
        raise SheetSelectionError("No worksheet contains the boundary label")
    best_rank = max(item.rank for item in ranked)
    best = [item for item in ranked if item.rank == best_rank]
    if len(best) != 1:
        if tie_breaker is not None:
            chosen = tie_breaker([item.value for item in best])
            if chosen is not None:
                return chosen
        names = ", ".join(item.title for item in best)
        raise SheetSelectionError(f"Multiple equally preferred size worksheets: {names}")
    return best[0].value

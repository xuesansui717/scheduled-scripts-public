from __future__ import annotations

import csv
from dataclasses import asdict
import json
from pathlib import Path
import re

from .models import ScanItem, ScanRun
from .sheet_naming import (
    DEFAULT_TIMEZONE,
    assess_sheet_naming,
    naming_uncertainty_records,
)

NAMING_UNCERTAINTIES_FILENAME = "naming-uncertainties.json"


def _safe_filename(value: str) -> str:
    return re.sub(r"[^A-Za-z0-9._-]", "_", value)[:120] or "unknown"


def preview_csv_name(style_no: str, source_token: str) -> str:
    return f"{_safe_filename(style_no)}-{source_token}.csv"


def companion_csv_name(style_no: str, source_token: str) -> str:
    return f"{_safe_filename(style_no)}-{source_token}-companion.csv"


def extra_csv_name(style_no: str, source_token: str, index: int) -> str:
    """Per-extra size tab CSV, keyed by the workbook-order index from the scan."""
    return f"{_safe_filename(style_no)}-{source_token}-extra-{index}.csv"


def write_reports(run: ScanRun, output_root: Path) -> tuple[Path, Path]:
    run_dir = output_root / run.run_id
    item_dir = run_dir / "items"
    item_dir.mkdir(parents=True, exist_ok=True)

    for item in run.items:
        if item.extracted is None:
            continue
        name = preview_csv_name(item.extracted.style_no, item.source.token)
        with (item_dir / name).open("w", encoding="utf-8", newline="") as handle:
            writer = csv.writer(handle)
            writer.writerows(item.extracted.rows)
        companion = item.extracted.companion
        if companion is not None:
            with (item_dir / companion_csv_name(item.extracted.style_no, item.source.token)).open(
                "w", encoding="utf-8", newline=""
            ) as handle:
                writer = csv.writer(handle)
                writer.writerows(companion.rows)
        for index, extra in enumerate(item.extracted.extra_sheets):
            with (item_dir / extra_csv_name(item.extracted.style_no, item.source.token, index)).open(
                "w", encoding="utf-8", newline=""
            ) as handle:
                writer = csv.writer(handle)
                writer.writerows(extra.rows)

    json_path = run_dir / "preview.json"
    json_path.write_text(json.dumps(run.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8")

    uncertainty_records = _collect_naming_uncertainties(run)
    (run_dir / NAMING_UNCERTAINTIES_FILENAME).write_text(
        json.dumps(
            {
                "generated_at": run.finished_at,
                "count": len(uncertainty_records),
                "items": uncertainty_records,
            },
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )

    markdown_path = run_dir / "preview.md"
    markdown_path.write_text(
        _render_markdown(run, uncertainty_records), encoding="utf-8"
    )
    return json_path, markdown_path


def _page_rows(item: ScanItem) -> dict[str, list[list[str]]]:
    extracted = item.extracted
    assert extracted is not None
    rows: dict[str, list[list[str]]] = {extracted.alias: extracted.rows}
    if extracted.companion is not None:
        rows[extracted.companion.title] = extracted.companion.rows
    for extra in extracted.extra_sheets:
        rows[extra.title] = extra.rows
    return rows


def _collect_naming_uncertainties(run: ScanRun) -> list[dict]:
    """Structured "待确认" rows for retained pages whose date order is contradictory."""
    records: list[dict] = []
    for item in run.items:
        if item.extracted is None:
            continue
        assessment = assess_sheet_naming(
            asdict(item.extracted),
            page_rows=_page_rows(item),
            created_time=item.source.created_time,
            modified_time=item.source.modified_time,
            timezone_name=DEFAULT_TIMEZONE,
        )
        records.extend(
            naming_uncertainty_records(
                assessment,
                source_token=item.source.token,
                created_time=item.source.created_time,
                modified_time=item.source.modified_time,
                timezone_name=DEFAULT_TIMEZONE,
            )
        )
    return records


def _companion_retention_lines(extracted) -> list[str]:
    """Describe retained companion/extra tabs and only count whole-tab stats."""
    lines: list[str] = []
    companion = getattr(extracted, "companion", None)
    extra_sheets = getattr(extracted, "extra_sheets", None) or []
    if companion is None and not extra_sheets:
        return lines
    counted_sheets = [extracted]
    cropped_titles: list[str] = []
    if companion is not None:
        if companion.boundary_row is None:
            counted_sheets.append(companion)
        else:
            cropped_titles.append(companion.title)
    for sheet in extra_sheets:
        if sheet.boundary_row is None:
            counted_sheets.append(sheet)
        else:
            cropped_titles.append(sheet.title)
    retained_merges = sum(sheet.merged_cells_count for sheet in counted_sheets)
    retained_images = sum(sheet.image_count for sheet in counted_sheets)
    lines.append(
        f"- 保留页源统计：合并单元格 {retained_merges}，"
        f"图片 {retained_images}（主表及整页保留页的源统计；"
        "按边界裁剪的伴随页/额外尺寸页仅校验保留区网格，"
        "不做整页图片/合并数量断言）。"
    )
    if cropped_titles:
        lines.append(
            "- 注意：按边界裁剪的页签（"
            + "、".join(cropped_titles)
            + "）只保留各自「裁床要求」边界以上的保留区网格，"
            "未按款过滤他款专属行。"
        )
    else:
        lines.append(
            "- 注意：伴随页/额外尺寸页当前整页保留（无边界空白伴随页或旧版快照），"
            "未按款过滤他款专属行。"
        )
    return lines


def _render_markdown(run: ScanRun, uncertainty_records: list[dict]) -> str:
    counts: dict[str, int] = {}
    for item in run.items:
        counts[item.action] = counts.get(item.action, 0) + 1
    lines = [
        f"# 尺寸表只读预览 {run.run_id}",
        "",
        "> 本报告只读取飞书并写入本地报告和 SQLite。未发送消息，未写入测试1，未写入正式部门目录。",
        "",
        f"- 开始时间：{run.started_at}",
        f"- 完成时间：{run.finished_at}",
        f"- 扫描源文件：{run.inventory_count}",
        f"- 排除条目：{run.excluded_count}",
        f"- 动作统计：{json.dumps(counts, ensure_ascii=False)}",
        "",
        "## 审核清单",
        "",
        "| 动作 | 款号 | 源文件 | 类型 | 尺寸标签 | 伴随页 | 额外尺寸页 | 部门 | 负责人 | 复制范围 | revision/mtime | 计划测试文件 | 说明 |",
        "| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |",
    ]
    for item in run.items:
        extracted = item.extracted
        source_link = f"[{_escape(item.source.name)}]({item.source.url})" if item.source.url else _escape(item.source.name)
        companion_title = extracted.companion.title if extracted and extracted.companion else ""
        extra_titles = (
            ", ".join(extra.title for extra in extracted.extra_sheets) if extracted else ""
        )
        lines.append(
            "| " + " | ".join(
                [
                    item.action,
                    extracted.style_no if extracted else "",
                    source_link,
                    item.source.item_type,
                    _escape(extracted.alias if extracted else ""),
                    _escape(companion_title),
                    _escape(extra_titles),
                    _escape(item.department),
                    _escape(", ".join(person.name for person in item.responsible_people) or "未配置"),
                    extracted.copy_range if extracted else "",
                    _escape((extracted.revision if extracted else "") or item.source.modified_time),
                    _escape(item.planned_test_filename),
                    _escape(item.reason),
                ]
            ) + " |"
        )

    shared_items = [
        item
        for item in run.items
        if item.extracted is not None
        and (
            item.extracted.filtered_rows
            or item.extracted.retained_style_mentions
            or item.extracted.deleted_source_rows
            or item.extracted.cell_overrides
            or item.extracted.style_field_status
            or item.extracted.style_field_warning
        )
    ]
    if shared_items:
        lines.extend(["", "## 共用尺寸页按款过滤记录（可审计）", ""])
        for item in shared_items:
            extracted = item.extracted
            assert extracted is not None
            lines.append(
                f"### {extracted.style_no} / {item.source.name}"
            )
            lines.append("")
            lines.append(
                f"- 复制范围：`{extracted.copy_range}`；原边界行：`{extracted.boundary_row}`；"
                f"过滤源行号：{extracted.deleted_source_rows or '无'}"
            )
            if extracted.filtered_rows:
                lines.extend(
                    [
                        "",
                        "| 过滤原行号 | 涉及款号 | 原因 | 原文 |",
                        "| --- | --- | --- | --- |",
                    ]
                )
                for decision in extracted.filtered_rows:
                    lines.append(
                        "| "
                        + " | ".join(
                            [
                                str(decision.row_number),
                                _escape("、".join(decision.styles)),
                                _escape(decision.reason),
                                _escape(decision.text),
                            ]
                        )
                        + " |"
                    )
            if extracted.retained_style_mentions:
                lines.extend(
                    [
                        "",
                        "| 保守保留原行号 | 涉及款号 | 原因 | 原文 |",
                        "| --- | --- | --- | --- |",
                    ]
                )
                for decision in extracted.retained_style_mentions:
                    lines.append(
                        "| "
                        + " | ".join(
                            [
                                str(decision.row_number),
                                _escape("、".join(decision.styles)),
                                _escape(decision.reason),
                                _escape(decision.text),
                            ]
                        )
                        + " |"
                    )
            if extracted.style_field_status:
                lines.append(f"- 表头款号字段状态：`{extracted.style_field_status}`")
                if extracted.style_field_warning:
                    lines.append(f"- 表头款号字段待确认原因：{_escape(extracted.style_field_warning)}")
            if extracted.cell_overrides:
                lines.append("")
                lines.append(
                    "- 表头款号单元格改写："
                    + "；".join(
                        f"`{coord}` -> `{value}`"
                        for coord, value in sorted(extracted.cell_overrides.items())
                    )
                )
            lines.extend(_companion_retention_lines(extracted))
            lines.append("")

    shared_ids = {id(item) for item in shared_items}
    other_multipage_items = [
        item
        for item in run.items
        if item.extracted is not None
        and id(item) not in shared_ids
        and (
            item.extracted.companion is not None
            or item.extracted.extra_sheets
        )
    ]
    if other_multipage_items:
        lines.extend(["", "## 伴随页/额外尺寸页保留记录", ""])
        for item in other_multipage_items:
            extracted = item.extracted
            assert extracted is not None
            lines.append(f"### {extracted.style_no} / {item.source.name}")
            lines.append("")
            lines.extend(_companion_retention_lines(extracted))
            lines.append("")

    lines.extend(
        [
            "",
            "## 命名不确定清单（待确认）",
            "",
            "> 仅在页签顺序与确认日期矛盾或日期晚于主表时，该款所有尺寸页签保持源页名不改，"
            "内容仍照常同步和裁剪；以下问题页需人工确认。无日期页面按第一版创建日期、"
            "最后一版修改日期兜底，中间版本留空，不再列入待确认。",
            "",
        ]
    )
    if uncertainty_records:
        lines.extend(
            [
                "| 款号 | 源文件 token | 源页签 | 角色 | 不确定原因 | 现有线索 | 建议 | 状态 |",
                "| --- | --- | --- | --- | --- | --- | --- | --- |",
            ]
        )
        for record in uncertainty_records:
            lines.append(
                "| " + " | ".join(
                    [
                        _escape(record.get("style_no") or ""),
                        _escape(record.get("source_token") or ""),
                        _escape(record.get("source_sheet") or ""),
                        _escape(record.get("role") or ""),
                        _escape(record.get("uncertainty_reason") or ""),
                        _escape(_render_clues(record.get("clues") or {})),
                        _escape(record.get("suggestion") or ""),
                        _escape(record.get("status") or ""),
                    ]
                ) + " |"
            )
    else:
        lines.append("- 无：所有保留尺寸页的日期与版本均可确定。")

    changed_items = [item for item in run.items if item.diff and item.action in ("新增", "更新")]
    if changed_items:
        lines.extend(["", "## 变更详情", ""])
        for item in changed_items:
            lines.extend(_render_diff(item))
    lines.extend(["", "## 提取内容", ""])
    for item in run.items:
        if item.extracted is None:
            continue
        filename = preview_csv_name(item.extracted.style_no, item.source.token)
        entry = f"- {item.extracted.style_no} / {item.source.name}：[查看完整提取 CSV](items/{filename})"
        if item.extracted.companion is not None:
            companion_filename = companion_csv_name(item.extracted.style_no, item.source.token)
            entry += f"；伴随页 {item.extracted.companion.title}：[查看伴随页 CSV](items/{companion_filename})"
        for index, extra in enumerate(item.extracted.extra_sheets):
            extra_filename = extra_csv_name(item.extracted.style_no, item.source.token, index)
            entry += f"；额外尺寸页 {extra.title}：[查看额外尺寸页 CSV](items/{extra_filename})"
        lines.append(entry)
    lines.append("")
    return "\n".join(lines)


def _render_diff(item: ScanItem) -> list[str]:
    assert item.diff is not None
    diff = item.diff
    lines = [
        f"### {item.extracted.style_no if item.extracted else item.source.name} - {item.action}",
        "",
        f"- 单元格：新增 {diff.added_count}，删除 {diff.removed_count}，修改 {diff.changed_count}",
        f"- 使用范围：`{diff.old_used_range or '-'} -> {diff.new_used_range or '-'}`",
        f"- 合并数量（源工作表）：`{diff.old_merge_count} -> {diff.new_merge_count}`",
        f"- 图片数量（源工作表）：`{diff.old_image_count} -> {diff.new_image_count}`",
    ]
    if item.action == "更新" and diff.changes:
        lines.extend(["", "| 坐标 | 类型 | 旧值 | 新值 |", "| --- | --- | --- | --- |"])
        for change in diff.changes[:100]:
            lines.append(
                f"| {change.coordinate} | {change.change_type} | {_escape(change.old_value or '')} | {_escape(change.new_value or '')} |"
            )
        if len(diff.changes) > 100:
            lines.append(f"| ... | ... | 其余 {len(diff.changes) - 100} 项见 JSON | |")
    lines.append("")
    return lines


def _render_clues(clues: dict) -> str:
    parts = [f"页名 {clues.get('sheet_title') or ''}"]
    content_dates = clues.get("content_dates") or []
    if content_dates:
        parts.append("页内日期 " + "、".join(str(value) for value in content_dates))
    if clues.get("source_created_date"):
        parts.append(f"源创建 {clues['source_created_date']}")
    if clues.get("source_modified_date"):
        parts.append(f"源修改 {clues['source_modified_date']}")
    return "；".join(parts)


def _escape(value: str) -> str:
    return str(value).replace("|", "\\|").replace("\n", "<br>")

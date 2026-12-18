from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
import logging
from pathlib import Path
import uuid
from zoneinfo import ZoneInfo

from .config import AppConfig
from .extraction import build_style_variant
from .feishu_reader import FeishuReader
from .lark_cli import ReadOnlyLarkCLI
from .models import (
    DriveItem,
    NonSizeWorkbookError,
    ResponsiblePerson,
    ScanItem,
    ScanRun,
)
from .report import write_reports
from .state import SnapshotStore, StateStore


LOGGER = logging.getLogger(__name__)


class PreviewService:
    def __init__(
        self,
        config: AppConfig,
        state_path: Path,
        report_dir: Path,
        *,
        store: StateStore | None = None,
    ) -> None:
        self.config = config
        self.store = store or SnapshotStore(state_path)
        self.report_dir = report_dir
        cli = ReadOnlyLarkCLI(
            identity=config.identity,
            timeout_seconds=config.command_timeout_seconds,
            retries=config.command_retries,
        )
        self.reader = FeishuReader(config, cli)
        self.timezone = ZoneInfo(config.timezone)

    def close(self) -> None:
        self.store.close()

    def scan(
        self,
        *,
        source_tokens: set[str] | None = None,
        max_items: int | None = None,
    ) -> tuple[ScanRun, Path, Path]:
        started = datetime.now(self.timezone)
        run_id = started.strftime("%Y%m%dT%H%M%S") + "-" + uuid.uuid4().hex[:8]
        started_at = started.isoformat()
        self.store.begin_run(run_id, started_at)
        inventory_count = excluded_count = 0
        try:
            inventory, excluded = self.reader.inventory()
            inventory_count = len(inventory)
            excluded_count = len(excluded)
            if source_tokens:
                inventory = [item for item in inventory if item.token in source_tokens]
            if max_items is not None:
                inventory = inventory[:max_items]
            department_mapping = self.reader.department_mapping()
            responsible_mapping = self.reader.responsible_mapping()
            items = self._extract_items(inventory, department_mapping, responsible_mapping, started)
            self._mark_duplicates(items)
            finished_at = datetime.now(self.timezone).isoformat()
            for item in items:
                self.store.save_item(run_id, finished_at, item)
            self.store.finish_run(run_id, finished_at, inventory_count, excluded_count)
            run = ScanRun(run_id, started_at, finished_at, items, inventory_count, excluded_count)
            json_path, markdown_path = write_reports(run, self.report_dir)
            return run, json_path, markdown_path
        except Exception as exc:
            finished_at = datetime.now(self.timezone).isoformat()
            self.store.finish_run(
                run_id,
                finished_at,
                inventory_count,
                excluded_count,
                error_message=str(exc),
            )
            raise

    def _extract_items(
        self,
        inventory: list[DriveItem],
        department_mapping: dict[str, list[str]],
        responsible_mapping: dict[str, list[ResponsiblePerson]],
        started: datetime,
    ) -> list[ScanItem]:
        extracted_by_token: dict[str, list[ScanItem]] = {}
        with ThreadPoolExecutor(max_workers=self.config.concurrency) as executor:
            futures = {
                executor.submit(
                    self._extract_one,
                    item,
                    department_mapping,
                    responsible_mapping,
                    started,
                ): item
                for item in inventory
            }
            for future in as_completed(futures):
                source = futures[future]
                try:
                    extracted_by_token[source.token] = future.result()
                except NonSizeWorkbookError as exc:
                    LOGGER.info("Skipping non-size workbook %s: %s", source.name, exc)
                    extracted_by_token[source.token] = [
                        ScanItem(
                            source=source,
                            action="跳过",
                            status="pending_review",
                            reason=str(exc),
                        )
                    ]
                except Exception as exc:
                    LOGGER.exception("Failed to extract %s", source.name)
                    extracted_by_token[source.token] = [
                        ScanItem(
                            source=source,
                            action="异常",
                            status="pending_review",
                            reason=str(exc),
                        )
                    ]
        return [
            candidate
            for item in inventory
            for candidate in extracted_by_token[item.token]
        ]

    def _extract_one(
        self,
        source: DriveItem,
        department_mapping: dict[str, list[str]],
        responsible_mapping: dict[str, list[ResponsiblePerson]],
        started: datetime,
    ) -> list[ScanItem]:
        extracted = self.reader.extract(source)
        # A source that explicitly serves several styles (shared size-sheet
        # title) gets one preview item per style, each with its own filtered
        # content, department lookup, target filename, content hash and
        # duplicate-conflict group. Per-style BOM tabs never expand this set.
        styles = list(
            dict.fromkeys(
                style
                for style in (extracted.style_nos or [extracted.style_no])
                if style
            )
        )
        if not styles:
            styles = [extracted.style_no]
        is_shared = len(styles) > 1
        items: list[ScanItem] = []
        for style_no in styles:
            style_extracted = build_style_variant(extracted, style_no)
            shared_note = ""
            if is_shared:
                removed = len(style_extracted.deleted_source_rows)
                removed_desc = (
                    f"过滤他款专属行 {removed} 行（原行号 "
                    + "、".join(str(number) for number in style_extracted.deleted_source_rows)
                    + "）"
                    if removed
                    else "未发现他款专属行需过滤"
                )
                retained = len(style_extracted.retained_style_mentions)
                retained_desc = (
                    f"；另有 {retained} 行含款号引用但归属不明或涉及多款，已保守保留并列入待确认"
                    if retained
                    else ""
                )
                status = style_extracted.style_field_status
                header_note = {
                    "rewritten": "表头款号字段已改写为目标款号",
                    "already_target": "表头款号字段已是目标款号",
                    "not_found": "未找到表头款号字段（未做款号改写）",
                    "unresolved": "表头款号字段无法安全识别，待人工确认",
                }.get(status, "表头款号字段状态待确认")
                shared_note = (
                    f"来自共用尺寸页，按目标款号 {style_no} 生成副本：{removed_desc}"
                    f"{retained_desc}；{header_note}"
                )
            departments = sorted(set(department_mapping.get(style_no, [])))
            routing_reason = ""
            department = ""
            if is_shared and style_extracted.style_field_status == "unresolved":
                routing_reason = style_extracted.style_field_warning or "表头款号字段无法安全识别"
            if len(departments) == 1:
                department = departments[0]
                if department not in self.config.targets.department_folders:
                    routing_reason = f"部门未映射到正式目录: {department}"
            elif not departments:
                routing_reason = "Base 未找到款号对应部门"
            else:
                routing_reason = f"Base 返回多个部门: {', '.join(departments)}"

            # Once a source has been written successfully, always compare against that
            # confirmed target baseline, keyed by both source and style so sibling
            # styles of one shared source never overwrite each other.
            previous = self.store.latest_synced(
                source.token, style_no
            ) or self.store.latest(source.token, style_no)
            action, diff = self.store.compare(previous, style_extracted)
            if routing_reason:
                action = "异常"
            reason = "; ".join(part for part in (shared_note, routing_reason) if part)
            filename = f"{style_no}尺寸表{started.strftime('%Y%m%d')}"
            items.append(
                ScanItem(
                    source=source,
                    action=action,
                    status="pending_review",
                    extracted=style_extracted,
                    department=department,
                    planned_test_filename=filename,
                    reason=reason,
                    diff=diff,
                    responsible_people=responsible_mapping.get(department, []),
                )
            )
        return items

    def _mark_duplicates(self, items: list[ScanItem]) -> None:
        source_config = getattr(self.config, "source", None)
        priority = dict(getattr(source_config, "style_source_priority", {}) or {})
        by_style: dict[str, list[ScanItem]] = {}
        for item in items:
            if item.extracted:
                by_style.setdefault(item.extracted.style_no, []).append(item)
        for style, duplicates in by_style.items():
            tokens = [item.source.token for item in duplicates]
            names = [item.source.name for item in duplicates]
            preferred = priority.get(style)
            if preferred:
                selected = [
                    item for item in duplicates if item.source.token == preferred
                ]
                if len(selected) > 1:
                    selected_tokens = {item.source.token for item in selected}
                    selected_names = ", ".join(item.source.name for item in selected)
                    for item in duplicates:
                        item.duplicate_tokens = sorted(
                            selected_tokens - {item.source.token}
                        )
                        item.action = "跳过"
                        duplicate_reason = (
                            f"同款号 {style} 的配置现行来源 {preferred} 出现多个同名来源，"
                            f"需确认唯一现行来源: {selected_names}"
                        )
                        item.reason = f"{item.reason}; {duplicate_reason}".strip("; ")
                    continue
                if not selected:
                    # The configured current source is not part of this scan
                    # (missing/excluded/failed extraction). Never fall back to
                    # an old single-style copy: keep it as history and surface
                    # the missing current source instead of writing stale data.
                    for item in duplicates:
                        item.duplicate_tokens = [preferred]
                        item.action = "跳过"
                        duplicate_reason = (
                            f"同款号 {style} 已配置现行共用来源 {preferred}，"
                            "但该来源未出现在本次扫描；旧/非现行来源保留历史、不作为候选"
                        )
                        item.reason = f"{item.reason}; {duplicate_reason}".strip("; ")
                    continue
                if len(selected) == 1:
                    winner = selected[0]
                    others = [
                        item for item in duplicates if item is not winner
                    ]
                    competing_shared = []
                    for item in others:
                        ext = item.extracted
                        declared = set(
                            (ext.style_nos if ext else None)
                            or ([ext.style_no] if ext and ext.style_no else [])
                        )
                        if len(declared) > 1:
                            competing_shared.append(item)
                    if competing_shared:
                        competing_names = ", ".join(
                            item.source.name for item in [winner, *competing_shared]
                        )
                        for item in duplicates:
                            item.duplicate_tokens = [
                                token for token in tokens if token != item.source.token
                            ]
                            item.action = "跳过"
                            duplicate_reason = (
                                f"同款号 {style} 的配置现行来源 {preferred} 与另一共用来源并存，"
                                f"需确认现行来源: {competing_names}"
                            )
                            item.reason = f"{item.reason}; {duplicate_reason}".strip("; ")
                        continue
                    winner.duplicate_tokens = []
                    for item in others:
                        item.duplicate_tokens = [preferred]
                        item.action = "跳过"
                        duplicate_reason = (
                            f"同款号 {style} 已配置现行共用来源 {preferred}"
                            f"（{winner.source.name}），此旧/非现行来源保留历史、不作为候选"
                        )
                        item.reason = f"{item.reason}; {duplicate_reason}".strip("; ")
                    continue
            if len(duplicates) < 2:
                continue
            for item in duplicates:
                item.duplicate_tokens = [token for token in tokens if token != item.source.token]
                item.action = "跳过"
                duplicate_reason = f"同款号 {style} 存在多个来源，优先级待确认: {', '.join(names)}"
                item.reason = f"{item.reason}; {duplicate_reason}".strip("; ")

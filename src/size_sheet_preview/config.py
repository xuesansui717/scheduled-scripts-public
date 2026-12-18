from __future__ import annotations

from dataclasses import dataclass
import os
from pathlib import Path
import tomllib


@dataclass(frozen=True)
class SourceConfig:
    root_folder_token: str
    season_folder_tokens: dict[str, str]
    discover_seasons: bool
    season_name_patterns: tuple[str, ...]
    allowed_categories: tuple[str, ...]
    excluded_name_patterns: tuple[str, ...]
    accepted_file_extensions: tuple[str, ...]
    sheet_aliases: tuple[str, ...]
    boundary_label: str
    # Current shared size-sheet source token per style. When configured, the
    # named shared source is the current candidate for that style and legacy
    # single-style copies are kept as history only.
    style_source_priority: dict[str, str]


@dataclass(frozen=True)
class DepartmentTableConfig:
    table_id: str
    view_id: str


@dataclass(frozen=True)
class BaseConfig:
    base_token: str
    table_id: str
    view_id: str
    supplementary_tables: tuple[DepartmentTableConfig, ...]
    style_field: str
    department_field: str
    operator_field: str
    source_id_field: str
    responsible_field: str
    responsible_mapping_table_id: str
    responsible_mapping_department_field: str
    responsible_mapping_person_field: str


@dataclass(frozen=True)
class TargetConfig:
    test_folder_token: str
    formal_root_folder_token: str
    test_department_folders: dict[str, str]
    department_folders: dict[str, str]


@dataclass(frozen=True)
class SafetyConfig:
    preview_only: bool
    notifications_enabled: bool
    test_writes_enabled: bool
    formal_writes_enabled: bool

    def assert_preview_only(self) -> None:
        if not self.preview_only:
            raise ValueError("This version only supports safety.preview_only=true")
        forbidden = {
            "formal_writes_enabled": self.formal_writes_enabled,
        }
        enabled = [name for name, value in forbidden.items() if value]
        if enabled:
            raise ValueError(f"Preview mode forbids enabled write features: {', '.join(enabled)}")


@dataclass(frozen=True)
class AppConfig:
    timezone: str
    tenant_domain: str
    identity: str
    command_timeout_seconds: int
    command_retries: int
    concurrency: int
    source: SourceConfig
    department_base: BaseConfig
    targets: TargetConfig
    safety: SafetyConfig


def load_config(path: Path) -> AppConfig:
    with path.open("rb") as handle:
        raw = tomllib.load(handle)

    source = raw["source"]
    base = raw["department_base"]
    targets = raw["targets"]
    safety = raw["safety"]
    supplementary_tables = tuple(
        DepartmentTableConfig(
            table_id=str(table["table_id"]),
            view_id=str(table.get("view_id", "")),
        )
        for table in base.get("supplementary_tables", [])
    )
    config = AppConfig(
        timezone=str(raw.get("timezone", "Asia/Shanghai")),
        tenant_domain=str(raw["tenant_domain"]),
        identity=str(os.getenv("LARK_IDENTITY", raw.get("identity", "user"))).strip().lower(),
        command_timeout_seconds=int(raw.get("command_timeout_seconds", 300)),
        command_retries=int(raw.get("command_retries", 2)),
        concurrency=max(1, int(os.getenv("SIZE_SHEET_CONCURRENCY", raw.get("concurrency", 3)))),
        source=SourceConfig(
            root_folder_token=str(source["root_folder_token"]),
            season_folder_tokens={str(k): str(v) for k, v in source["season_folder_tokens"].items()},
            discover_seasons=bool(source.get("discover_seasons", False)),
            season_name_patterns=tuple(
                str(v) for v in source.get("season_name_patterns", [r"^\d{2}(?:SS|AW)$", r"^老款$"])
            ),
            allowed_categories=tuple(str(v) for v in source["allowed_categories"]),
            excluded_name_patterns=tuple(str(v) for v in source.get("excluded_name_patterns", [])),
            accepted_file_extensions=tuple(
                str(v).lower() for v in source.get("accepted_file_extensions", [".xlsx"])
            ),
            sheet_aliases=tuple(str(v) for v in source["sheet_aliases"]),
            boundary_label=str(source["boundary_label"]),
            style_source_priority={
                str(k).strip().upper(): str(v).strip()
                for k, v in source.get("style_source_priority", {}).items()
            },
        ),
        department_base=BaseConfig(
            base_token=str(base["base_token"]),
            table_id=str(base["table_id"]),
            view_id=str(base.get("view_id", "")),
            supplementary_tables=supplementary_tables,
            style_field=str(base["style_field"]),
            department_field=str(base["department_field"]),
            operator_field=str(base.get("operator_field", "运营")),
            source_id_field=str(base["source_id_field"]),
            responsible_field=str(base.get("responsible_field", "负责人")),
            responsible_mapping_table_id=str(base["responsible_mapping_table_id"]),
            responsible_mapping_department_field=str(base.get("responsible_mapping_department_field", "部门")),
            responsible_mapping_person_field=str(base.get("responsible_mapping_person_field", "负责人")),
        ),
        targets=TargetConfig(
            test_folder_token=str(targets["test_folder_token"]),
            formal_root_folder_token=str(targets["formal_root_folder_token"]),
            test_department_folders={
                str(k): str(v) for k, v in targets.get("test_department_folders", {}).items()
            },
            department_folders={str(k): str(v) for k, v in targets["department_folders"].items()},
        ),
        safety=SafetyConfig(
            preview_only=bool(safety.get("preview_only", True)),
            notifications_enabled=bool(safety.get("notifications_enabled", False)),
            test_writes_enabled=bool(safety.get("test_writes_enabled", False)),
            formal_writes_enabled=bool(safety.get("formal_writes_enabled", False)),
        ),
    )
    config.safety.assert_preview_only()
    if config.identity not in {"user", "bot"}:
        raise ValueError("LARK_IDENTITY must be 'user' or 'bot'")
    return config

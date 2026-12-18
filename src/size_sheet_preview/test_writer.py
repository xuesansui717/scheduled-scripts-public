from __future__ import annotations

import csv
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation
from itertools import zip_longest
import json
import logging
from pathlib import Path
import re
import subprocess
import tempfile
import time
import zipfile
from typing import Any
from zoneinfo import ZoneInfo

from .extraction import (
    COMPANION_SHEET_TITLE,
    column_name,
    normalize_label,
    parse_annotated_csv,
    read_compact_grid,
)
from .report import companion_csv_name, extra_csv_name, preview_csv_name
from .sheet_naming import (
    ROLE_COMPANION,
    ROLE_EXTRA,
    ROLE_PRIMARY,
    NamingAssessment,
    PlannedSheet,
    SheetNamePlan,
    assess_sheet_naming,
)
from .workbook_conversion import WorkbookConversionError, convert_xlsm_to_xlsx

LOGGER = logging.getLogger(__name__)


class TestWriteError(RuntimeError):
    pass


class TargetContentMismatch(TestWriteError):
    pass


DISPIMG_FORMULA = re.compile(r"^\s*=DISPIMG\(", re.IGNORECASE)
DATED_SIZE_SHEET_NAME = re.compile(r"^(.+)尺寸表(\d{8})$")
PERCENT_VALUE = re.compile(r"^\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s*%\s*$")
CHINESE_DATE_VALUE = re.compile(r"^\s*(\d{1,2})月(\d{1,2})日\s*$")
ISO_DATE_VALUE = re.compile(r"^\s*\d{4}[-/]\d{1,2}[-/]\d{1,2}\s*$")


class TestWriteLarkCLI:
    """Write adapter restricted to newly-created test copies."""

    def __init__(self, identity: str = "user", timeout_seconds: int = 300) -> None:
        self.identity = identity
        self.timeout_seconds = timeout_seconds
        self.owned_copy_tokens: set[str] = set()

    def execute(
        self,
        prefix: tuple[str, ...],
        arguments: list[str],
        *,
        cwd: Path | None = None,
    ) -> dict[str, Any]:
        completed = subprocess.run(
            ["lark-cli", *prefix, *arguments, "--as", self.identity],
            capture_output=True,
            text=True,
            timeout=self.timeout_seconds,
            check=False,
            cwd=cwd,
            env={
                **__import__("os").environ,
                "LARKSUITE_CLI_NO_UPDATE_NOTIFIER": "1",
                "LARKSUITE_CLI_NO_SKILLS_NOTIFIER": "1",
            },
        )
        stream = completed.stdout if completed.stdout.strip() else completed.stderr
        try:
            payload = json.loads(stream)
        except json.JSONDecodeError as exc:
            raise TestWriteError(stream.strip() or f"lark-cli exited {completed.returncode}") from exc
        if completed.returncode != 0 or not payload.get("ok", False):
            error = payload.get("error", {})
            raise TestWriteError(str(error.get("message") or error or payload))
        return payload

    def inspect_folder(self, domain: str, token: str) -> dict[str, Any]:
        return self.execute(
            ("drive", "+inspect"),
            ["--url", f"https://{domain}/drive/folder/{token}", "--format", "json"],
        )["data"]

    def list_folder(self, token: str) -> list[dict[str, Any]]:
        files: list[dict[str, Any]] = []
        page_token = ""
        while True:
            params: dict[str, Any] = {"folder_token": token, "page_size": 200}
            if page_token:
                params["page_token"] = page_token
            payload = self.execute(
                ("drive", "files", "list"),
                ["--params", json.dumps(params), "--format", "json"],
            )
            data = payload["data"]
            files.extend(data.get("files", []))
            if not data.get("has_more"):
                break
            page_token = str(data.get("next_page_token") or "")
            if not page_token:
                raise TestWriteError(
                    "Folder listing has_more=true but no next_page_token"
                )
        return files

    def delete_file(self, token: str, file_type: str = "sheet") -> None:
        """Move an outdated generated copy to the Feishu trash.

        Callers must only pass tokens discovered by listing a validated target
        folder and whose names match the dated size-sheet pattern.
        """
        last_error: Exception | None = None
        for attempt in range(3):
            try:
                self.execute(
                    ("drive", "+delete"),
                    [
                        "--file-token", token,
                        "--type", file_type,
                        "--yes",
                        "--format", "json",
                    ],
                )
                return
            except Exception as exc:  # noqa: BLE001 - retry CLI/API transients
                last_error = exc
                if attempt < 2:
                    time.sleep(1.5 * (attempt + 1))
        raise TestWriteError(f"Failed to delete outdated target {token}: {last_error}")

    def copy_sheet(self, source_token: str, folder_token: str, name: str) -> dict[str, Any]:
        payload = self.execute(
            ("drive", "files", "copy"),
            [
                "--params", json.dumps({"file_token": source_token}),
                "--data", json.dumps(
                    {"folder_token": folder_token, "name": name, "type": "sheet"},
                    ensure_ascii=False,
                ),
                "--format", "json",
            ],
        )
        copied = payload["data"]["file"]
        self.owned_copy_tokens.add(str(copied["token"]))
        return copied

    def import_workbook_file(
        self,
        source_token: str,
        source_name: str,
        folder_token: str,
        target_name: str,
    ) -> dict[str, Any]:
        safe_name = Path(source_name).name
        suffix = Path(safe_name).suffix.lower()
        if suffix not in {".xlsx", ".xls", ".xlsm", ".csv"}:
            raise TestWriteError(f"Unsupported source file type: {source_name}")
        with tempfile.TemporaryDirectory(prefix="size-sheet-import-") as temp_dir:
            temp_path = Path(temp_dir)
            local_path = temp_path / safe_name
            self.execute(
                ("drive", "+download"),
                [
                    "--file-token", source_token,
                    "--output", safe_name,
                    "--overwrite",
                    "--format", "json",
                ],
                cwd=temp_path,
            )
            if not local_path.is_file():
                raise TestWriteError(f"Downloaded source file not found: {source_name}")
            upload_name = safe_name
            if suffix == ".xlsm":
                # Feishu's workbook import expects xlsx for macro-enabled
                # files; convert a local copy while leaving the downloaded
                # original untouched.
                upload_name = f"{Path(safe_name).stem}.xlsx"
                converted_path = temp_path / upload_name
                try:
                    convert_xlsm_to_xlsx(local_path, converted_path)
                except (WorkbookConversionError, zipfile.BadZipFile, OSError) as exc:
                    raise TestWriteError(
                        f"Failed to convert macro-enabled workbook {source_name}: {exc}"
                    ) from exc
            payload = self.execute(
                ("sheets", "+workbook-import"),
                [
                    "--file", upload_name,
                    "--folder-token", folder_token,
                    "--name", target_name,
                    "--format", "json",
                ],
                cwd=temp_path,
            )
        imported = payload.get("data") or {}
        token = str(imported.get("token") or "")
        if not token:
            raise TestWriteError(f"Workbook import did not return a token: {source_name}")
        self.owned_copy_tokens.add(token)
        return {
            "token": token,
            "name": target_name,
            "type": "sheet",
            "url": imported.get("url"),
        }

    def workbook_info(self, token: str) -> dict[str, Any]:
        last_error: TestWriteError | None = None
        for attempt in range(12):
            try:
                payload = self.execute(
                    ("sheets", "+workbook-info"),
                    ["--spreadsheet-token", token, "--format", "json"],
                )
            except TestWriteError as exc:
                last_error = exc
                if "HistoryContentMeta not exist" not in str(exc) or attempt >= 11:
                    raise
                time.sleep(5)
                continue
            data = payload.get("data")
            if data and data.get("sheets"):
                return data
            if attempt < 11:
                time.sleep(5)
        detail = f": {last_error}" if last_error else ""
        raise TestWriteError(f"Copied workbook did not become ready within 60 seconds: {token}{detail}")

    def csv_get(self, token: str, sheet_id: str, a1_range: str) -> dict[str, Any]:
        return self.execute(
            ("sheets", "+csv-get"),
            [
                "--spreadsheet-token", token,
                "--sheet-id", sheet_id,
                "--range", a1_range,
                "--max-chars", "500000",
                "--format", "json",
            ],
        )["data"]

    def preflight(self, token: str, sheet_id: str, row_count: int, column_name: str) -> None:
        full_range = f"A1:{column_name}{row_count}"
        self.execute(
            ("sheets", "+sheet-info"),
            [
                "--spreadsheet-token", token,
                "--sheet-id", sheet_id,
                "--range", full_range,
                "--include", "merges,hidden_rows,hidden_cols,groups,frozen",
                "--format", "json",
            ],
        )
        cells = self.execute(
            ("sheets", "+cells-get"),
            [
                "--spreadsheet-token", token,
                "--sheet-id", sheet_id,
                "--range", full_range,
                "--include", "value,formula,data_validation",
                "--max-chars", "500000",
                "--format", "json",
            ],
        )["data"]
        if cells.get("has_more"):
            raise TestWriteError(f"Preflight cells were truncated for {token}")

    def delete_rows(self, token: str, sheet_id: str, row_range: str) -> None:
        self._assert_owned(token)
        self.execute(
            ("sheets", "+dim-delete"),
            [
                "--spreadsheet-token", token,
                "--sheet-id", sheet_id,
                "--range", row_range,
                "--yes",
            ],
        )

    def set_cell_value(self, token: str, sheet_id: str, coordinate: str, value: str) -> None:
        """Write one header cell (only on an owned target copy).

        Used to rewrite the 款号 field of a shared size-sheet copy to its
        target style before verification reads the cell back.
        """
        self._assert_owned(token)
        self.execute(
            ("sheets", "+cells-set"),
            [
                "--spreadsheet-token", token,
                "--sheet-id", sheet_id,
                "--range", coordinate,
                "--cells", json.dumps([[{"value": value}]], ensure_ascii=False),
                "--format", "json",
            ],
        )

    def clear_row(self, token: str, sheet_id: str, column_count: int) -> None:
        """Clear retained cells of the first row after a boundary_row=1 crop.

        The row dimension stays alive (deleting every row leaves no grid to
        verify and can be rejected by Feishu). Only cell content is cleared,
        leaving formatting intact.
        """
        self._assert_owned(token)
        self.execute(
            ("sheets", "+cells-clear"),
            [
                "--spreadsheet-token", token,
                "--sheet-id", sheet_id,
                "--range", f"A1:{column_name(column_count)}1",
                "--scope", "content",
                "--yes",
                "--format", "json",
            ],
        )

    def delete_sheet(self, token: str, sheet_id: str) -> None:
        self._assert_owned(token)
        self.execute(
            ("sheets", "+sheet-delete"),
            ["--spreadsheet-token", token, "--sheet-id", sheet_id, "--yes"],
        )

    def unhide_sheet(self, token: str, sheet_id: str) -> None:
        self._assert_owned(token)
        self.execute(
            ("sheets", "+sheet-unhide"),
            ["--spreadsheet-token", token, "--sheet-id", sheet_id, "--format", "json"],
        )

    def rename_sheet(self, token: str, sheet_id: str, title: str) -> None:
        """Rename a retained tab inside the target workbook.

        This is a mutating call; callers restrict it to the retained tabs of a
        target copy that already passed structural validation. It is never
        destructive: the tab keeps its id, cells and formatting.
        """
        self.execute(
            ("sheets", "+sheet-rename"),
            [
                "--spreadsheet-token", token,
                "--sheet-id", sheet_id,
                "--title", title,
                "--format", "json",
            ],
        )

    def move_sheet(self, token: str, sheet_id: str, index: int) -> None:
        """Move a retained tab to its planned position (0-based)."""
        self.execute(
            ("sheets", "+sheet-move"),
            [
                "--spreadsheet-token", token,
                "--sheet-id", sheet_id,
                "--index", str(index),
                "--format", "json",
            ],
        )

    def _assert_owned(self, token: str) -> None:
        if token not in self.owned_copy_tokens:
            raise TestWriteError(f"Refusing destructive operation on non-copy token: {token}")


def _column_from_range(a1_range: str) -> str:
    match = re.fullmatch(r"A1:([A-Z]+)\d+", a1_range)
    if not match:
        raise TestWriteError(f"Unsupported copy range: {a1_range}")
    return match.group(1)


def _rows_in_range(a1_range: str) -> int:
    match = re.fullmatch(r"A1:[A-Z]+(\d+)", a1_range)
    if not match:
        raise TestWriteError(f"Unsupported copy range: {a1_range}")
    return int(match.group(1))


def _column_number(letters: str) -> int:
    value = 0
    for character in letters:
        value = value * 26 + (ord(character) - ord("A") + 1)
    return value


def _shared_filter_metadata(
    extracted: dict[str, Any],
) -> tuple[int, int, list[int], dict[str, str]]:
    """Validate per-style filter metadata before any destructive write.

    Returns ``(boundary_row, final_rows, deleted_source_rows, cell_overrides)``.
    Legacy payloads without the filter keys behave exactly as before: no rows
    removed beyond the boundary, final row count is ``boundary_row - 1``.
    """
    try:
        boundary = int(extracted["boundary_row"])
        copy_range = str(extracted["copy_range"])
        final_rows = _rows_in_range(copy_range)
        last_column = _column_from_range(copy_range)
    except (KeyError, TypeError, ValueError) as exc:
        raise TestWriteError(f"Invalid extracted range metadata: {exc}") from exc
    deleted_raw = extracted.get("deleted_source_rows") or []
    overrides_raw = extracted.get("cell_overrides") or {}
    if not isinstance(deleted_raw, list) or not isinstance(overrides_raw, dict):
        raise TestWriteError("Invalid shared filter metadata types")
    deleted: list[int] = []
    for value in deleted_raw:
        if isinstance(value, bool) or not isinstance(value, int):
            raise TestWriteError(f"Invalid deleted source row: {value!r}")
        if value < 1 or value >= boundary or value in deleted:
            raise TestWriteError(
                f"Deleted source row {value} is outside 1..{boundary - 1} or duplicated"
            )
        deleted.append(value)
    deleted.sort()
    if final_rows != boundary - 1 - len(deleted):
        raise TestWriteError(
            f"Filtered copy range {copy_range} has {final_rows} rows but boundary "
            f"{boundary} minus {len(deleted)} filtered rows expects "
            f"{boundary - 1 - len(deleted)}"
        )
    max_columns = _column_number(last_column)
    overrides: dict[str, str] = {}
    for coordinate, value in overrides_raw.items():
        match = re.fullmatch(r"([A-Z]+)(\d+)", str(coordinate))
        if not match:
            raise TestWriteError(f"Invalid override coordinate: {coordinate!r}")
        column, row = match.groups()
        if (
            _column_number(column) > max_columns
            or int(row) < 1
            or int(row) > final_rows
        ):
            raise TestWriteError(
                f"Override coordinate {coordinate} is outside {copy_range}"
            )
        if not isinstance(value, str):
            raise TestWriteError(f"Override value for {coordinate} must be a string")
        overrides[str(coordinate)] = value
    return boundary, final_rows, deleted, overrides


def _shared_filter_audit(item: dict[str, Any]) -> dict[str, Any] | None:
    extracted = item.get("extracted") or {}
    keys = (
        "filtered_rows",
        "retained_style_mentions",
        "deleted_source_rows",
        "cell_overrides",
    )
    if not any(extracted.get(key) for key in keys):
        return None
    return {
        "deleted_source_rows": list(extracted.get("deleted_source_rows") or []),
        "filtered_rows": list(extracted.get("filtered_rows") or []),
        "retained_style_mentions": list(
            extracted.get("retained_style_mentions") or []
        ),
        "cell_overrides": dict(extracted.get("cell_overrides") or {}),
    }


def _load_csv(path: Path) -> list[list[str]]:
    with path.open(encoding="utf-8", newline="") as handle:
        return [[str(value) for value in row] for row in csv.reader(handle)]


def _page_rows_from_csvs(
    item_dir: Path,
    extracted: dict[str, Any],
    source_token: str,
) -> dict[str, list[list[str]]]:
    """Retained grids for every planned page, keyed by source tab title.

    The scan wrote one CSV per retained page. A missing CSV (legacy report or
    a scan that failed to persist it) simply means no content date is
    available for that page, which keeps the whole style on its source titles.
    """
    style_no = str(extracted.get("style_no") or "")
    rows_by_title: dict[str, list[list[str]]] = {}

    def load(path: Path) -> list[list[str]] | None:
        return _load_csv(path) if path.is_file() else None

    primary = load(item_dir / preview_csv_name(style_no, source_token))
    if primary is not None:
        rows_by_title[str(extracted["alias"])] = primary
    companion = extracted.get("companion")
    if companion:
        companion_rows = load(item_dir / companion_csv_name(style_no, source_token))
        if companion_rows is not None:
            rows_by_title[str(companion["title"])] = companion_rows
    for index, extra in enumerate(extracted.get("extra_sheets") or []):
        extra_rows = load(item_dir / extra_csv_name(style_no, source_token, index))
        if extra_rows is not None:
            rows_by_title[str(extra["title"])] = extra_rows
    return rows_by_title


def _naming_result(assessment: NamingAssessment) -> dict[str, Any]:
    return {
        "tab_naming": "planned" if assessment.plan is not None else "kept_source_names",
        "naming_uncertainty_count": len(assessment.uncertainties),
    }


def _remote_rows(data: dict[str, Any]) -> list[list[str]]:
    if data.get("has_more"):
        raise TestWriteError("Verification CSV was truncated")
    return [cells for _, cells in parse_annotated_csv(str(data.get("annotated_csv", "")))]


def _first_row_difference(expected: list[list[str]], actual: list[list[str]]) -> str:
    for row_index, (expected_row, actual_row) in enumerate(
        zip_longest(expected, actual, fillvalue=[]), start=1
    ):
        for column_index, (expected_value, actual_value) in enumerate(
            zip_longest(expected_row, actual_row, fillvalue=""), start=1
        ):
            if expected_value != actual_value:
                return (
                    f"first difference at row {row_index} column {column_index}: "
                    f"{expected_value!r} != {actual_value!r}"
                )
    return "row counts differ"


def _decimal_value(value: str) -> Decimal | None:
    try:
        return Decimal(value.strip())
    except (InvalidOperation, ValueError):
        return None


def _date_parts(value: str) -> tuple[int, int] | None:
    match = CHINESE_DATE_VALUE.fullmatch(value)
    if match:
        return int(match.group(1)), int(match.group(2))
    if ISO_DATE_VALUE.fullmatch(value):
        parts = re.split(r"[-/]", value.strip())
        return int(parts[1]), int(parts[2])
    return None


def _excel_serial_date(value: str) -> tuple[int, int] | None:
    number = _decimal_value(value)
    if number is None or number != number.to_integral_value():
        return None
    serial = int(number)
    # This range covers normal workbook dates while avoiding treating a size
    # measurement or style number as a date unless the other side is date text.
    if not 1 <= serial <= 100000:
        return None
    converted = date(1899, 12, 30) + timedelta(days=serial)
    return converted.month, converted.day


def _values_match(local_value: str, remote_value: str) -> bool:
    if local_value == remote_value:
        return True
    local_text = str(local_value)
    remote_text = str(remote_value)
    local_date = _date_parts(local_text)
    remote_date = _date_parts(remote_text)
    if local_date and remote_date:
        return local_date == remote_date
    if remote_date:
        serial_date = _excel_serial_date(local_text)
        if serial_date:
            return serial_date == remote_date
    if local_date:
        serial_date = _excel_serial_date(remote_text)
        if serial_date:
            return serial_date == local_date

    local_percent = PERCENT_VALUE.fullmatch(local_text)
    remote_percent = PERCENT_VALUE.fullmatch(remote_text)
    local_number = _decimal_value(local_text)
    remote_number = _decimal_value(remote_text)
    if local_percent and remote_number is not None:
        return Decimal(local_percent.group(1)) / Decimal(100) == remote_number
    if remote_percent and local_number is not None:
        return local_number == Decimal(remote_percent.group(1)) / Decimal(100)
    if local_number is not None and remote_number is not None:
        return local_number == remote_number
    return False


def _compare_rows_allowing_imported_images(
    local: list[list[str]],
    remote: list[list[str]],
) -> tuple[int, list[tuple[int, int, str, str]]]:
    converted_image_cells = 0
    differences: list[tuple[int, int, str, str]] = []
    for row_index in range(max(len(local), len(remote))):
        local_row = local[row_index] if row_index < len(local) else []
        remote_row = remote[row_index] if row_index < len(remote) else []
        for column_index, (local_value, remote_value) in enumerate(
            zip_longest(local_row, remote_row, fillvalue=""),
            start=1,
        ):
            if _values_match(local_value, remote_value):
                continue
            if DISPIMG_FORMULA.match(local_value) and remote_value.strip().upper() in {
                "",
                "#NAME?",
            }:
                converted_image_cells += 1
                continue
            differences.append((row_index + 1, column_index, local_value, remote_value))
    return converted_image_cells, differences


def _range_bounds(a1_range: str) -> tuple[int, int]:
    if not a1_range:
        return 0, 0
    match = re.fullmatch(r"A1:([A-Z]+)(\d+)", a1_range)
    if not match:
        raise ValueError(f"Unsupported compact range: {a1_range}")
    return int(match.group(2)), _column_number(match.group(1))


def _imported_image_range_issue(
    local: list[list[str]],
    scanned_range: str,
    target_range: str,
) -> str | None:
    """Explain why a compact range differs after workbook import, if invalid.

    Imported workbooks can turn a trailing =DISPIMG(...) into an empty cell,
    shrinking the remote compact range on its right or bottom edge. That
    shrink is accepted only when every non-whitespace local cell outside the
    target rectangle is a DISPIMG formula; target content beyond the scanned
    range is always rejected.
    """
    scanned_rows, scanned_columns = _range_bounds(scanned_range)
    target_rows, target_columns = _range_bounds(target_range)
    if target_rows > scanned_rows or target_columns > scanned_columns:
        return (
            f"has compact range {target_range or '(blank)'} beyond scanned "
            f"{scanned_range or '(blank)'}"
        )
    if target_rows == scanned_rows and target_columns == scanned_columns:
        return None
    for row_number, row in enumerate(local, start=1):
        for column_number, value in enumerate(row, start=1):
            if row_number <= target_rows and column_number <= target_columns:
                continue
            text = str(value)
            if not text.strip():
                continue
            if not DISPIMG_FORMULA.match(text):
                return (
                    f"has compact range {target_range or '(blank)'} instead of scanned "
                    f"{scanned_range or '(blank)'}"
                )
    return None


class DepartmentTestWriter:
    def __init__(self, cli: TestWriteLarkCLI, tenant_domain: str, timezone: str) -> None:
        self.cli = cli
        self.tenant_domain = tenant_domain
        self.timezone = ZoneInfo(timezone)

    def write(
        self,
        report_path: Path,
        department: str,
        target_folder_token: str,
        expected_folder_title: str,
        manifest_dir: Path,
        max_items: int | None = None,
        repair_existing: bool = False,
    ) -> tuple[Path, list[dict[str, Any]]]:
        folder = self.cli.inspect_folder(self.tenant_domain, target_folder_token)
        if folder.get("type") != "folder" or folder.get("title") != expected_folder_title:
            raise TestWriteError(
                f"Target folder mismatch: expected {expected_folder_title!r}, got {folder.get('title')!r}"
            )
        report = json.loads(report_path.read_text(encoding="utf-8"))
        selected = [
            item
            for item in report["items"]
            if item.get("department") == department
            and item.get("action") not in ("异常", "跳过")
            and item.get("source", {}).get("item_type") in {"sheet", "file"}
        ]
        if not selected:
            raise TestWriteError(f"No report items found for department: {department}")
        if max_items is not None:
            if max_items < 1:
                raise TestWriteError("max_items must be >= 1")
            selected = selected[:max_items]

        existing_by_name: dict[str, list[dict[str, Any]]] = {}
        for file in self.cli.list_folder(target_folder_token):
            existing_by_name.setdefault(str(file.get("name", "")), []).append(file)

        item_dir = report_path.parent / "items"
        manifest_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now(self.timezone).strftime("%Y%m%dT%H%M%S")
        manifest_path = manifest_dir / f"{stamp}-test-write.json"
        results: list[dict[str, Any]] = []
        for item in selected:
            started = time.perf_counter()
            filter_audit = _shared_filter_audit(item)
            try:
                result = self._write_one(
                    item,
                    item_dir,
                    target_folder_token,
                    existing_by_name,
                    repair_existing=repair_existing,
                )
                if filter_audit is not None:
                    result["shared_filter"] = filter_audit
            except Exception as exc:
                result = {
                    "style_no": item.get("extracted", {}).get("style_no"),
                    "source_token": item.get("source", {}).get("token"),
                    "target_name": item.get("planned_test_filename"),
                    "status": "failed",
                    "error": str(exc),
                    "failure_stage": getattr(self, "stage", "prepare"),
                }
                if filter_audit is not None:
                    result["shared_filter"] = filter_audit
                results.append({**result, "elapsed_seconds": round(time.perf_counter() - started, 3)})
                manifest_path.write_text(
                    json.dumps(
                        {
                            "department": department,
                            "target_folder_token": target_folder_token,
                            "target_folder_title": expected_folder_title,
                            "source_report": str(report_path),
                            "items": results,
                            "total_elapsed_seconds": round(
                                sum(float(row.get("elapsed_seconds", 0)) for row in results), 3
                            ),
                        },
                        ensure_ascii=False,
                        indent=2,
                    ),
                    encoding="utf-8",
                )
                continue
            result["elapsed_seconds"] = round(time.perf_counter() - started, 3)
            results.append(result)
            manifest_path.write_text(
                json.dumps(
                    {
                        "department": department,
                        "target_folder_token": target_folder_token,
                        "target_folder_title": expected_folder_title,
                        "source_report": str(report_path),
                        "items": results,
                        "total_elapsed_seconds": round(
                            sum(float(row.get("elapsed_seconds", 0)) for row in results), 3
                        ),
                    },
                    ensure_ascii=False,
                    indent=2,
                ),
                encoding="utf-8",
            )
        return manifest_path, results

    def _write_one(
        self,
        item: dict[str, Any],
        item_dir: Path,
        target_folder_token: str,
        existing_by_name: dict[str, list[dict[str, Any]]],
        *,
        repair_existing: bool = False,
    ) -> dict[str, Any]:
        source = item["source"]
        extracted = item["extracted"]
        name = item["planned_test_filename"]
        # Target tab names are planned on the write side only: page titles do
        # not enter the extraction hash, so naming never flips a scan into an
        # update. Dates come from the page title/content, then the positional
        # fallback (first=source creation, last=source modification, middle
        # blank). Contradictory evidence keeps every source tab name.
        assessment = assess_sheet_naming(
            extracted,
            page_rows=_page_rows_from_csvs(
                item_dir, extracted, str(source.get("token") or "")
            ),
            created_time=source.get("created_time") or "",
            modified_time=source.get("modified_time") or "",
            timezone_name=str(self.timezone),
        )
        name_plan = assessment.plan
        naming_result = _naming_result(assessment)
        # Reports generated before companion/extra-sheet support lack the
        # ``companion`` or ``extra_sheets`` key entirely (fresh reports always
        # carry both, even as an explicit null/empty list). Such a legacy
        # report must never replace or prune a verified multi-tab target, nor
        # trim a newly copied size tab away: check the current source workbook
        # read-only and demand a fresh scan when it now has a separate exact
        # 尺码表 tab or any other size tab (「尺寸/尺码」) beyond the primary.
        # XLSX sources keep the legacy path.
        if (
            ("companion" not in extracted or "extra_sheets" not in extracted)
            and source.get("item_type") == "sheet"
        ):
            if self._source_has_unscanned_size_tabs(str(source["token"]), extracted):
                raise TestWriteError(
                    f"Report for {extracted.get('style_no')} predates extra size tab scanning but "
                    f"source workbook {source['token']} now contains additional size tabs "
                    f"(exact '{COMPANION_SHEET_TITLE}' or 「尺寸/尺码」-titled); "
                    "run a fresh scan before writing"
                )
        # Only Feishu sheet items may be reused/verified for the planned name.
        # A folder or an upload that happens to share the name is left alone
        # (it is never verified, pruned, or handed to workbook_info).
        existing = _sheet_targets(existing_by_name.get(name, []))
        fresh_copy = False
        if len(existing) > 1:
            raise TestWriteError(f"Multiple target files already exist with name: {name}")
        if existing:
            target = existing[0]
            status = "existing_verified"
            if repair_existing:
                self.stage = "verify_repair"
                try:
                    self._verify(
                        str(target["token"]),
                        source["token"],
                        extracted,
                        item_dir,
                        allow_imported_images=source.get("item_type") == "file",
                        name_plan=name_plan,
                    )
                except TargetContentMismatch as exc:
                    if "worksheets" not in str(exc):
                        raise
                    # This is an explicitly requested repair of a target in
                    # the validated test folder, so allow the safe trim path
                    # to remove only its extra sheets.
                    self.cli.owned_copy_tokens.add(str(target["token"]))
                    self._trim_new_copy(str(target["token"]), extracted, name_plan)
                    status = "repaired"
            elif name_plan is not None:
                # Same-day target with a certain naming plan: apply tab
                # renames first and never touch content.  A stale body is
                # reported as its own status instead of failing the style.
                return self._write_existing_same_name(
                    target,
                    name,
                    source,
                    extracted,
                    item_dir,
                    name_plan,
                    existing_by_name,
                    naming_result,
                )
        else:
            historical = _versioned_targets(existing_by_name, str(extracted["style_no"]))
            if historical:
                latest_name, latest_target = historical[0]
                self.stage = "verify_historical"
                try:
                    verification = self._verify(
                        str(latest_target["token"]),
                        source["token"],
                        extracted,
                        item_dir,
                        allow_imported_images=source.get("item_type") == "file",
                        name_plan=name_plan,
                    )
                except TargetContentMismatch:
                    status = "updated"
                else:
                    removed, prune_failures = self._prune_older_versions(
                        existing_by_name,
                        str(extracted["style_no"]),
                        latest_name,
                        str(latest_target["token"]),
                    )
                    return {
                        "style_no": extracted["style_no"],
                        "source_token": source["token"],
                        "target_token": str(latest_target["token"]),
                        "target_name": latest_name,
                        "target_url": latest_target.get("url")
                        or f"https://{self.tenant_domain}/sheets/{latest_target['token']}",
                        "status": "unchanged_verified",
                        "removed_old_versions": removed,
                        "prune_failures": prune_failures,
                        **naming_result,
                        **verification,
                    }
            else:
                status = "created"
            fresh_copy = True
            if source.get("item_type") == "sheet":
                target = self.cli.copy_sheet(source["token"], target_folder_token, name)
            elif source.get("item_type") == "file":
                target = self.cli.import_workbook_file(
                    source["token"],
                    source["name"],
                    target_folder_token,
                    name,
                )
            else:
                raise TestWriteError(f"Unsupported source item type: {source.get('item_type')}")
            self.stage = "copy_trim"
            try:
                self._trim_new_copy(str(target["token"]), extracted, name_plan)
            except Exception as exc:
                cleanup_error = self._discard_failed_copy(target, name, existing_by_name)
                if cleanup_error is not None:
                    raise TestWriteError(
                        f"{exc}; cleanup of failed copy {target['token']} also failed: "
                        f"{cleanup_error}"
                    ) from exc
                raise
            existing_by_name.setdefault(name, []).append(target)

        target_token = str(target["token"])
        self.stage = "verify"
        try:
            verification = self._verify(
                target_token,
                source["token"],
                extracted,
                item_dir,
                allow_imported_images=source.get("item_type") == "file",
                name_plan=name_plan,
            )
        except Exception as exc:
            # A freshly created owned copy that fails verification is moved to
            # the trash so the planned name stays free for a corrected run;
            # no prune runs here, keeping valid historical targets intact.
            if fresh_copy:
                cleanup_error = self._discard_failed_copy(target, name, existing_by_name)
                if cleanup_error is not None:
                    raise TestWriteError(
                        f"{exc}; cleanup of failed copy {target_token} also failed: "
                        f"{cleanup_error}"
                    ) from exc
            raise
        removed, prune_failures = self._prune_older_versions(
            existing_by_name,
            str(extracted["style_no"]),
            name,
            target_token,
        )
        return {
            "style_no": extracted["style_no"],
            "source_token": source["token"],
            "target_token": target_token,
            "target_name": name,
            "target_url": target.get("url") or f"https://{self.tenant_domain}/sheets/{target_token}",
            "status": status,
            "removed_old_versions": removed,
            "prune_failures": prune_failures,
            **naming_result,
            **verification,
        }

    def _write_existing_same_name(
        self,
        target: dict[str, Any],
        name: str,
        source: dict[str, Any],
        extracted: dict[str, Any],
        item_dir: Path,
        name_plan: SheetNamePlan,
        existing_by_name: dict[str, list[dict[str, Any]]],
        naming_result: dict[str, Any],
    ) -> dict[str, Any]:
        """Handle today's target when it already exists under the planned name.

        Rename/reorder tabs first and read the new names back; content is only
        verified, never rewritten (no trim, no cell writes, no old-version
        prune).  When the body no longer matches the fresh scan the style is
        reported as ``renamed_content_stale`` so tomorrow's dated file can
        rebuild it, instead of failing the whole style.  A structural/rename
        failure still fails, and carries the content mismatch as context.
        """
        target_token = str(target["token"])
        allow_imported_images = source.get("item_type") == "file"
        try:
            resolved = self._migrate_target_sheet_names(target_token, extracted, name_plan)
        except Exception as exc:
            mismatch = self._best_effort_content_mismatch(
                target_token, source, extracted, item_dir, name_plan
            )
            detail = f"; content mismatch: {mismatch}" if mismatch else ""
            raise TestWriteError(
                f"Renaming existing target {name!r} failed: {exc}{detail}"
            ) from exc
        actual_sheet_names = [
            str(sheet.get("title") or sheet.get("sheet_name") or "")
            for sheet in resolved["workbook"]["sheets"]
        ]
        try:
            verification = self._verify_resolved_content(
                target_token,
                str(source["token"]),
                extracted,
                item_dir,
                resolved,
                allow_imported_images=allow_imported_images,
                name_plan=name_plan,
            )
        except TargetContentMismatch as exc:
            return {
                "style_no": extracted["style_no"],
                "source_token": source["token"],
                "target_token": target_token,
                "target_name": name,
                "target_url": target.get("url")
                or f"https://{self.tenant_domain}/sheets/{target_token}",
                "status": "renamed_content_stale",
                "removed_old_versions": [],
                "prune_failures": [],
                "content_mismatch": str(exc)[:500],
                "target_sheet_names": actual_sheet_names,
                **naming_result,
            }
        removed, prune_failures = self._prune_older_versions(
            existing_by_name,
            str(extracted["style_no"]),
            name,
            target_token,
        )
        return {
            "style_no": extracted["style_no"],
            "source_token": source["token"],
            "target_token": target_token,
            "target_name": name,
            "target_url": target.get("url")
            or f"https://{self.tenant_domain}/sheets/{target_token}",
            "status": "existing_verified",
            "removed_old_versions": removed,
            "prune_failures": prune_failures,
            **naming_result,
            **verification,
        }

    def _best_effort_content_mismatch(
        self,
        target_token: str,
        source: dict[str, Any],
        extracted: dict[str, Any],
        item_dir: Path,
        name_plan: SheetNamePlan,
    ) -> str | None:
        """Collect the content mismatch for a failed rename, read-only.

        Rename failures must still report why the body is stale when that can
        be inspected.  Resolution problems before the rename are reported as
        an unavailable check rather than masking the rename error.
        """
        try:
            workbook = self.cli.workbook_info(target_token)
            sheets_by_title = self._sheets_by_title(workbook, target_token)
            (
                sheet,
                companion_sheet,
                extra_sheet_list,
                _legacy_pages,
                _by_page,
            ) = self._resolve_planned_sheets(
                target_token,
                workbook,
                sheets_by_title,
                extracted,
                name_plan,
                allow_legacy_titles=True,
            )
        except Exception as exc:  # noqa: BLE001 - context for the rename failure
            return f"content check unavailable: {exc}"
        resolved = {
            "workbook": workbook,
            "sheet": sheet,
            "companion_sheet": companion_sheet,
            "extra_sheet_list": extra_sheet_list,
        }
        try:
            self._verify_resolved_content(
                target_token,
                str(source["token"]),
                extracted,
                item_dir,
                resolved,
                allow_imported_images=source.get("item_type") == "file",
                name_plan=name_plan,
            )
        except TargetContentMismatch as exc:
            return str(exc)[:500]
        except Exception as exc:  # noqa: BLE001 - context for the rename failure
            return f"content check failed: {exc}"
        return None

    def _source_has_unscanned_size_tabs(self, source_token: str, extracted: dict[str, Any]) -> bool:
        """Read-only check: does the source now hold a size tab (exact 尺码表,
        or any 「尺寸/尺码」-titled tab) that the (legacy) scan did not capture
        as its companion or as an extra sheet? Only the workbook sheet list is
        read; no cell or write API is involved."""
        workbook = self.cli.workbook_info(source_token)
        alias_title = normalize_label(str(extracted.get("alias") or ""))
        companion_title = normalize_label(COMPANION_SHEET_TITLE)
        alias_ids: set[str] = set()
        retained_ids: set[str] = set()
        for sheet in workbook.get("sheets", []):
            sheet_id = str(sheet.get("sheet_id") or "")
            title = normalize_label(sheet.get("title") or sheet.get("sheet_name"))
            if title == alias_title and sheet_id:
                alias_ids.add(sheet_id)
            if title == companion_title or "尺寸" in title or "尺码" in title:
                retained_ids.add(sheet_id)
        # When the primary tab itself is the exact 尺码表, its id sits in
        # alias_ids, so nothing separate counts as retained.
        return bool(retained_ids - alias_ids)

    def _discard_failed_copy(
        self,
        target: dict[str, Any],
        name: str,
        existing_by_name: dict[str, list[dict[str, Any]]],
    ) -> Exception | None:
        """Move a freshly created owned copy that failed trim/verify to the
        trash, keeping the planned target name free and every pre-existing
        historical target untouched. Narrowly scoped: only tokens this call
        created (registered in ``owned_copy_tokens``) are removed; anything
        else is logged and kept. Returns the cleanup error, if any."""
        token = str(target.get("token") or "")
        entries = existing_by_name.get(name, [])
        existing_by_name[name] = [
            entry for entry in entries if str(entry.get("token")) != token
        ]
        if not token or token not in self.cli.owned_copy_tokens:
            LOGGER.warning(
                "Keeping unverified target %s (%s): not an owned fresh copy", name, token
            )
            return None
        try:
            self.cli.delete_file(token, str(target.get("type") or "sheet"))
            return None
        except Exception as exc:  # noqa: BLE001 - reported alongside the original failure
            LOGGER.warning("Failed to discard failed copy %s (%s): %s", name, token, exc)
            return exc

    def _prune_older_versions(
        self,
        existing_by_name: dict[str, list[dict[str, Any]]],
        style_no: str,
        keep_name: str,
        keep_token: str,
    ) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
        """Delete dated copies of the same style except the verified latest one."""
        removed: list[dict[str, Any]] = []
        failures: list[dict[str, Any]] = []
        try:
            versions = _versioned_targets(existing_by_name, style_no)
        except TestWriteError as exc:
            return [], [{"name": keep_name, "token": keep_token, "error": str(exc)}]
        for version_name, target in versions:
            token = str(target["token"])
            if version_name == keep_name or token == keep_token:
                continue
            try:
                self.cli.delete_file(token, str(target.get("type") or "sheet"))
            except Exception as exc:  # noqa: BLE001 - keep the verified latest copy
                LOGGER.warning(
                    "Failed to prune old size sheet %s (%s): %s",
                    version_name,
                    token,
                    exc,
                )
                failures.append({"name": version_name, "token": token, "error": str(exc)})
                continue
            removed.append({"name": version_name, "token": token})
            existing_by_name.pop(version_name, None)
        return removed, failures

    @staticmethod
    def _match_retained_sheet(
        sheets: list[dict[str, Any]],
        title_candidates: list[str],
        *,
        description: str,
        token: str,
        exclude_ids: set[str] | None = None,
    ) -> dict[str, Any]:
        """Resolve one retained tab by its planned or legacy source title.

        The trim runs on a whole-workbook copy carrying source titles. The
        same resolver also runs on an explicitly repaired existing target that
        may already carry the new ``尺寸表X.0-日期`` names, so both the planned
        and the legacy title are accepted. Two distinct tabs matching the
        candidates is ambiguous and fails for review.
        """
        excluded = exclude_ids or set()
        keys = {normalize_label(title) for title in title_candidates if title}
        matches = {
            str(sheet.get("sheet_id")): sheet
            for sheet in sheets
            if str(sheet.get("sheet_id")) not in excluded
            and normalize_label(sheet.get("title") or sheet.get("sheet_name")) in keys
        }
        if len(matches) != 1:
            raise TestWriteError(
                f"Expected one {description} in copy {token}, got {len(matches)}"
            )
        return next(iter(matches.values()))

    def _trim_new_copy(
        self,
        token: str,
        extracted: dict[str, Any],
        name_plan: SheetNamePlan | None = None,
    ) -> None:
        workbook = self.cli.workbook_info(token)
        primary_candidates = [str(extracted["alias"])]
        if name_plan is not None:
            primary_page = name_plan.page_for_role(ROLE_PRIMARY)
            primary_candidates.append(primary_page.target_title)
        size_sheet = self._match_retained_sheet(
            workbook["sheets"],
            primary_candidates,
            description=f"size sheet {extracted['alias']!r}",
            token=token,
        )
        primary_sheet_id = str(size_sheet["sheet_id"])
        keep_sheet_ids = {primary_sheet_id}
        retained_trims: list[tuple[str, int, int]] = []
        retained_first_row_clears: list[tuple[str, int, int]] = []
        companion = extracted.get("companion")
        if companion:
            # Validate every expected tab before any destructive trim.
            companion_candidates = [str(companion["title"])]
            if name_plan is not None:
                companion_candidates.append(
                    name_plan.page_for_role(ROLE_COMPANION, str(companion["title"])).target_title
                )
            companion_sheet = self._match_retained_sheet(
                workbook["sheets"],
                companion_candidates,
                description=f"companion sheet {companion['title']!r}",
                token=token,
                exclude_ids={primary_sheet_id},
            )
            # A blank cropped companion snapshot has no row floor to enforce;
            # the tab is kept regardless because it may carry formatting or
            # images.
            expected_companion_rows = (
                _rows_in_range(companion["copy_range"]) if companion["copy_range"] else 0
            )
            if expected_companion_rows and int(companion_sheet.get("row_count", 0)) < expected_companion_rows:
                raise TestWriteError(
                    f"Companion sheet {companion['title']!r} in copy {token} has fewer rows "
                    f"than the scanned tab"
                )
            companion_boundary = companion.get("boundary_row")
            if companion_boundary is not None:
                companion_boundary = int(companion_boundary)
                if companion_boundary < 1:
                    raise TestWriteError(
                        f"Companion sheet {companion['title']!r} has an invalid boundary row "
                        f"{companion_boundary}; refusing to trim the copy"
                    )
                if expected_companion_rows >= companion_boundary:
                    raise TestWriteError(
                        f"Companion sheet {companion['title']!r} scanned range "
                        f"{companion['copy_range']} reaches its boundary row "
                        f"{companion_boundary}; run a fresh scan"
                    )
                target_companion_rows = int(companion_sheet.get("row_count", 0))
                if companion_boundary == 1:
                    target_companion_columns = int(
                        companion_sheet.get("column_count", 0)
                    )
                    if target_companion_rows < 1 or target_companion_columns < 1:
                        raise TestWriteError(
                            f"Companion sheet {companion['title']!r} in copy {token} "
                            "has no row/column space to keep a blank first row "
                            f"(rows={target_companion_rows}, "
                            f"columns={target_companion_columns})"
                        )
                    retained_first_row_clears.append(
                        (
                            str(companion_sheet["sheet_id"]),
                            target_companion_rows,
                            target_companion_columns,
                        )
                    )
                else:
                    retained_trims.append(
                        (
                            str(companion_sheet["sheet_id"]),
                            companion_boundary,
                            target_companion_rows,
                        )
                    )
            keep_sheet_ids.add(str(companion_sheet["sheet_id"]))
        for extra in extracted.get("extra_sheets") or []:
            # Validate each expected extra tab before any destructive trim.
            extra_candidates = [str(extra["title"])]
            if name_plan is not None:
                planned_title = name_plan.target_title_for(extra["title"])
                if planned_title:
                    extra_candidates.append(planned_title)
            extra_sheet = self._match_retained_sheet(
                workbook["sheets"],
                extra_candidates,
                description=f"extra size sheet {extra['title']!r}",
                token=token,
                exclude_ids=keep_sheet_ids,
            )
            extra_title = str(extra["title"])
            expected_extra_rows = (
                _rows_in_range(extra["copy_range"]) if extra["copy_range"] else 0
            )
            if expected_extra_rows and int(extra_sheet.get("row_count", 0)) < expected_extra_rows:
                raise TestWriteError(
                    f"Extra size sheet {extra_title!r} in copy {token} has fewer rows "
                    f"than the scanned tab"
                )
            boundary_row = extra.get("boundary_row")
            if boundary_row is not None:
                boundary_row = int(boundary_row)
                if boundary_row < 1:
                    raise TestWriteError(
                        f"Extra size sheet {extra_title!r} has an invalid boundary row "
                        f"{boundary_row}; refusing to trim the copy"
                    )
                # Every retained extra size tab is cropped at its own 裁床要求
                # boundary exactly like the primary tab, so scanned rows can
                # never reach the boundary row itself.
                if expected_extra_rows >= boundary_row:
                    raise TestWriteError(
                        f"Extra size sheet {extra_title!r} scanned range {extra['copy_range']} "
                        f"reaches its boundary row {boundary_row}; run a fresh scan"
                    )
                target_extra_rows = int(extra_sheet.get("row_count", 0))
                if boundary_row == 1:
                    target_extra_columns = int(extra_sheet.get("column_count", 0))
                    if target_extra_rows < 1 or target_extra_columns < 1:
                        raise TestWriteError(
                            f"Extra size sheet {extra_title!r} in copy {token} "
                            "has no row/column space to keep a blank first row "
                            f"(rows={target_extra_rows}, "
                            f"columns={target_extra_columns})"
                        )
                    retained_first_row_clears.append(
                        (
                            str(extra_sheet["sheet_id"]),
                            target_extra_rows,
                            target_extra_columns,
                        )
                    )
                else:
                    retained_trims.append(
                        (
                            str(extra_sheet["sheet_id"]),
                            boundary_row,
                            target_extra_rows,
                        )
                    )
            keep_sheet_ids.add(str(extra_sheet["sheet_id"]))
        # The copy is a whole-workbook snapshot taken after the scan. If a size
        # tab (exact 尺码表 or 「尺寸/尺码」-titled) shows up here without being
        # part of the scanned retention set (source changed between scan and
        # copy, or a legacy report missed it), fail closed instead of deleting
        # a tab we never verified.
        for sheet in workbook["sheets"]:
            if str(sheet.get("sheet_id")) in keep_sheet_ids:
                continue
            title = normalize_label(sheet.get("title") or sheet.get("sheet_name"))
            if title == normalize_label(COMPANION_SHEET_TITLE) or "尺寸" in title or "尺码" in title:
                raise TestWriteError(
                    f"Copy {token} contains size tab {sheet.get('title') or sheet.get('sheet_name')!r} "
                    "that the scan did not capture as companion or extra sheet; run a fresh "
                    "scan instead of trimming it away"
                )
        boundary, final_rows, deleted_source_rows, cell_overrides = (
            _shared_filter_metadata(extracted)
        )
        row_count = int(size_sheet["row_count"])
        last_column = _column_from_range(extracted["copy_range"])
        skip_final_delete = boundary > row_count
        intermediate_rows = row_count if skip_final_delete else boundary - 1
        if intermediate_rows == boundary - 1:
            apply_filter = True
        elif intermediate_rows == final_rows:
            # A repaired target that was already filtered by an earlier run:
            # its rows are already compacted to the final per-style layout.
            apply_filter = False
        else:
            raise TestWriteError(
                f"Copy {token} has {row_count} rows, incompatible with boundary "
                f"{boundary} and expected final {final_rows} rows; refusing to trim"
            )
        # Feishu refuses to delete/hide a sheet unless at least two sheets are
        # visible.  Make every sheet visible first; the final delete then
        # leaves exactly the retained sheets (primary, companion, extras)
        # visible.
        for sheet in workbook["sheets"]:
            if sheet.get("is_hidden"):
                self.cli.unhide_sheet(token, str(sheet["sheet_id"]))
        self.cli.preflight(token, primary_sheet_id, row_count, last_column)
        # The primary dimensions tab, the exact 尺码表 companion and every
        # extra size tab are all cropped at their own 裁床要求 boundary.
        if not skip_final_delete:
            self.cli.delete_rows(token, primary_sheet_id, f"{boundary}:{row_count}")
        if apply_filter:
            # Delete per-style exclusive rows from the bottom up so earlier
            # source row numbers stay valid until their turn, then rewrite the
            # 款号 header cell(s) to the target style.
            for row_number in sorted(deleted_source_rows, reverse=True):
                self.cli.delete_rows(
                    token, primary_sheet_id, f"{row_number}:{row_number}"
                )
        # An already-filtered target may still have a stale 款号 field; keep
        # overrides idempotent so repair/reuse paths converge to the target.
        for coordinate in sorted(cell_overrides):
            self.cli.set_cell_value(
                token, primary_sheet_id, coordinate, cell_overrides[coordinate]
            )
        for sheet_id, retained_row_count, retained_column_count in retained_first_row_clears:
            if retained_row_count > 1:
                self.cli.delete_rows(token, sheet_id, f"2:{retained_row_count}")
            self.cli.clear_row(token, sheet_id, retained_column_count)
        for sheet_id, retained_boundary, retained_row_count in retained_trims:
            if retained_boundary <= retained_row_count:
                self.cli.delete_rows(
                    token, sheet_id, f"{retained_boundary}:{retained_row_count}"
                )
        for sheet in workbook["sheets"]:
            if str(sheet["sheet_id"]) not in keep_sheet_ids:
                self.cli.delete_sheet(token, str(sheet["sheet_id"]))

    def _sheets_by_title(
        self, workbook: dict[str, Any], target_token: str
    ) -> dict[str, list[dict[str, Any]]]:
        sheets_by_title: dict[str, list[dict[str, Any]]] = {}
        for sheet in workbook["sheets"]:
            title_key = normalize_label(sheet.get("title") or sheet.get("sheet_name"))
            sheets_by_title.setdefault(title_key, []).append(sheet)
        duplicate_titles = sorted(
            title for title, group in sheets_by_title.items() if len(group) > 1
        )
        if duplicate_titles:
            raise TargetContentMismatch(
                f"Target {target_token} has duplicate worksheets with titles {duplicate_titles}"
            )
        return sheets_by_title

    def _resolve_planned_sheets(
        self,
        target_token: str,
        workbook: dict[str, Any],
        sheets_by_title: dict[str, list[dict[str, Any]]],
        extracted: dict[str, Any],
        name_plan: SheetNamePlan,
        *,
        allow_legacy_titles: bool,
    ) -> tuple[
        dict[str, Any],
        dict[str, Any] | None,
        list[dict[str, Any]],
        list[PlannedSheet],
        dict[PlannedSheet, dict[str, Any]],
    ]:
        """Resolve every retained tab by planned name, falling back to its
        legacy source title while the target still carries old names."""
        by_page: dict[PlannedSheet, dict[str, Any]] = {}
        used_ids: set[str] = set()
        legacy_pages: list[PlannedSheet] = []
        for page in name_plan.pages:
            target_key = normalize_label(page.target_title)
            source_key = normalize_label(page.source_title)
            target_matches = sheets_by_title.get(target_key, [])
            source_matches = sheets_by_title.get(source_key, [])
            target_ids = {str(sheet.get("sheet_id")) for sheet in target_matches}
            source_ids = {str(sheet.get("sheet_id")) for sheet in source_matches}
            if target_matches and source_matches and target_ids != source_ids:
                raise TargetContentMismatch(
                    f"Target {target_token} holds both the planned tab {page.target_title!r} "
                    f"and a legacy tab {page.source_title!r} for the same retained page"
                )
            matches = target_matches or source_matches
            if len(matches) != 1:
                raise TargetContentMismatch(
                    f"Target {target_token} is missing retained worksheet "
                    f"{page.target_title!r} (source {page.source_title!r}); "
                    f"found {len(matches)} matches"
                )
            if not target_matches:
                if not allow_legacy_titles:
                    raise TestWriteError(
                        f"Target {target_token} still carries legacy worksheet title "
                        f"{page.source_title!r} instead of {page.target_title!r} after renaming"
                    )
                legacy_pages.append(page)
            sheet = matches[0]
            sheet_id = str(sheet.get("sheet_id"))
            if sheet_id in used_ids:
                raise TargetContentMismatch(
                    f"Target {target_token} matched worksheet {sheet_id} to more than one "
                    "retained page"
                )
            used_ids.add(sheet_id)
            by_page[page] = sheet
        if len(used_ids) != len(workbook["sheets"]):
            titles = sorted(
                normalize_label(sheet.get("title") or sheet.get("sheet_name"))
                for sheet in workbook["sheets"]
            )
            raise TargetContentMismatch(
                f"Target {target_token} has {len(workbook['sheets'])} worksheets "
                f"{titles} instead of expected "
                f"{sorted(normalize_label(page.target_title) for page in name_plan.pages)}"
            )
        primary_page = name_plan.page_for_role(ROLE_PRIMARY)
        primary_sheet = by_page[primary_page]
        companion_sheet: dict[str, Any] | None = None
        if extracted.get("companion"):
            companion_page = name_plan.page_for_role(
                ROLE_COMPANION, str(extracted["companion"]["title"])
            )
            companion_sheet = by_page[companion_page]
        extra_sheets: list[dict[str, Any]] = []
        for extra in extracted.get("extra_sheets") or []:
            planned_title = name_plan.target_title_for(extra["title"])
            page = next(
                page for page in name_plan.pages
                if page.role == ROLE_EXTRA and page.target_title == planned_title
            )
            extra_sheets.append(by_page[page])
        return primary_sheet, companion_sheet, extra_sheets, legacy_pages, by_page

    def _apply_sheet_names(
        self,
        target_token: str,
        name_plan: SheetNamePlan,
        workbook: dict[str, Any],
        by_page: dict[PlannedSheet, dict[str, Any]],
    ) -> None:
        """Rename retained tabs to the planned names and reorder them 1.0→N.0.

        Renames are refused if any other worksheet already owns a planned
        title, so a stray tab is never silently overwritten.
        """
        owners: dict[str, set[str]] = {}
        for sheet in workbook["sheets"]:
            owners.setdefault(
                normalize_label(sheet.get("title") or sheet.get("sheet_name")), set()
            ).add(str(sheet.get("sheet_id")))
        for page in name_plan.pages:
            sheet_id = str(by_page[page].get("sheet_id"))
            conflicting = owners.get(normalize_label(page.target_title), set()) - {sheet_id}
            if conflicting:
                raise TestWriteError(
                    f"Target {target_token} already has a worksheet named "
                    f"{page.target_title!r}; refusing to rename over it"
                )
        for page in name_plan.pages:
            sheet = by_page[page]
            current = normalize_label(sheet.get("title") or sheet.get("sheet_name"))
            if current != normalize_label(page.target_title):
                self.cli.rename_sheet(target_token, str(sheet["sheet_id"]), page.target_title)
        current_order = [str(sheet["sheet_id"]) for sheet in workbook["sheets"]]
        desired_order = [str(by_page[page]["sheet_id"]) for page in name_plan.pages]
        for index, sheet_id in enumerate(desired_order):
            position = current_order.index(sheet_id)
            if position == index:
                continue
            self.cli.move_sheet(target_token, sheet_id, index)
            current_order.pop(position)
            current_order.insert(index, sheet_id)

    def _verify(
        self,
        target_token: str,
        source_token: str,
        extracted: dict[str, Any],
        item_dir: Path,
        allow_imported_images: bool = False,
        name_plan: SheetNamePlan | None = None,
    ) -> dict[str, Any]:
        if name_plan is None:
            resolved = self._resolve_unplanned_target(target_token, extracted)
        else:
            # Migrate existing targets in place: resolve by planned name or by
            # the legacy source title, rename/reorder, then verify over the
            # final names (read back from the workbook).
            resolved = self._migrate_target_sheet_names(target_token, extracted, name_plan)
        return self._verify_resolved_content(
            target_token,
            source_token,
            extracted,
            item_dir,
            resolved,
            allow_imported_images=allow_imported_images,
            name_plan=name_plan,
        )

    def _resolve_unplanned_target(
        self, target_token: str, extracted: dict[str, Any]
    ) -> dict[str, Any]:
        """Resolve tabs by their source names when no naming plan exists."""
        companion = extracted.get("companion")
        extras = extracted.get("extra_sheets") or []
        workbook = self.cli.workbook_info(target_token)
        sheets_by_title = self._sheets_by_title(workbook, target_token)
        expected_titles = {normalize_label(extracted["alias"])}
        if companion:
            expected_titles.add(normalize_label(companion["title"]))
        for extra in extras:
            expected_titles.add(normalize_label(extra["title"]))
        if set(sheets_by_title) != expected_titles:
            raise TargetContentMismatch(
                f"Target {target_token} has {len(workbook['sheets'])} worksheets "
                f"{sorted(sheets_by_title)} instead of expected {sorted(expected_titles)}"
            )
        return {
            "workbook": workbook,
            "sheet": sheets_by_title[normalize_label(extracted["alias"])][0],
            "companion_sheet": (
                sheets_by_title[normalize_label(companion["title"])][0]
                if companion
                else None
            ),
            "extra_sheet_list": [
                sheets_by_title[normalize_label(extra["title"])][0] for extra in extras
            ],
        }

    def _migrate_target_sheet_names(
        self,
        target_token: str,
        extracted: dict[str, Any],
        name_plan: SheetNamePlan,
    ) -> dict[str, Any]:
        """Rename/reorder retained tabs to the planned names, then read them
        back and confirm the final names and order.  Only tab metadata is
        touched here; cell content is never written."""
        workbook = self.cli.workbook_info(target_token)
        sheets_by_title = self._sheets_by_title(workbook, target_token)
        (
            sheet,
            companion_sheet,
            extra_sheet_list,
            _legacy_pages,
            by_page,
        ) = self._resolve_planned_sheets(
            target_token,
            workbook,
            sheets_by_title,
            extracted,
            name_plan,
            allow_legacy_titles=True,
        )
        self._apply_sheet_names(target_token, name_plan, workbook, by_page)
        workbook = self.cli.workbook_info(target_token)
        sheets_by_title = self._sheets_by_title(workbook, target_token)
        (
            sheet,
            companion_sheet,
            extra_sheet_list,
            legacy_pages,
            _by_page,
        ) = self._resolve_planned_sheets(
            target_token,
            workbook,
            sheets_by_title,
            extracted,
            name_plan,
            allow_legacy_titles=False,
        )
        if legacy_pages:
            raise TestWriteError(
                f"Target {target_token} still carries legacy worksheet titles "
                "after renaming"
            )
        final_titles = [
            normalize_label(sitem.get("title") or sitem.get("sheet_name"))
            for sitem in workbook["sheets"]
        ]
        planned_titles = [
            normalize_label(page.target_title) for page in name_plan.pages
        ]
        if final_titles != planned_titles:
            raise TestWriteError(
                f"Target {target_token} worksheet order {final_titles} does not "
                f"match the planned order {planned_titles}"
            )
        return {
            "workbook": workbook,
            "sheet": sheet,
            "companion_sheet": companion_sheet,
            "extra_sheet_list": extra_sheet_list,
        }

    def _verify_resolved_content(
        self,
        target_token: str,
        source_token: str,
        extracted: dict[str, Any],
        item_dir: Path,
        resolved: dict[str, Any],
        *,
        allow_imported_images: bool = False,
        name_plan: SheetNamePlan | None = None,
    ) -> dict[str, Any]:
        workbook = resolved["workbook"]
        sheet = resolved["sheet"]
        companion_sheet = resolved["companion_sheet"]
        extra_sheet_list = resolved["extra_sheet_list"]
        companion = extracted.get("companion")
        extras = extracted.get("extra_sheets") or []
        _boundary, expected_rows, _deleted, _overrides = _shared_filter_metadata(
            extracted
        )
        if int(sheet["row_count"]) != expected_rows:
            raise TargetContentMismatch(
                f"Target {target_token} row count mismatch: {sheet['row_count']} != {expected_rows}"
            )
        remote = _remote_rows(
            self.cli.csv_get(target_token, str(sheet["sheet_id"]), extracted["copy_range"])
        )
        local_path = item_dir / preview_csv_name(extracted["style_no"], source_token)
        local = _load_csv(local_path)
        converted_image_cells = 0
        image_verification = "not_checked"
        if allow_imported_images:
            converted_image_cells, differences = _compare_rows_allowing_imported_images(local, remote)
            if differences:
                row, column, local_value, remote_value = differences[0]
                raise TargetContentMismatch(
                    f"Target values do not match preview CSV: {extracted['style_no']} "
                    f"({len(differences)} cells; first R{row}C{column}: "
                    f"{local_value!r} != {remote_value!r})"
                )
            expected_images = int(extracted.get("image_count", 0))
            actual_images = int(sheet.get("float_image_count", 0))
            image_verification = "matched" if actual_images == expected_images else "count_warning"
        elif remote != local:
            raise TargetContentMismatch(
                f"Target values do not match preview CSV: {extracted['style_no']}"
            )
        if any(normalize_label(cell) == "裁床要求" for row in remote for cell in row):
            raise TargetContentMismatch(f"Boundary label remains in target: {extracted['style_no']}")
        verification = {
            "sheet_name": sheet.get("title") or sheet.get("sheet_name"),
            "verified_range": extracted["copy_range"],
            "verified_rows": len(remote),
            "revision": workbook.get("revision"),
            "converted_image_cells": converted_image_cells,
            "expected_image_count": int(extracted.get("image_count", 0)),
            "actual_image_count": int(sheet.get("float_image_count", 0)),
            "image_verification": image_verification,
        }
        if companion and companion_sheet is not None:
            companion_local = _load_csv(
                item_dir / companion_csv_name(extracted["style_no"], source_token)
            )
            # Incomplete target metadata or a malformed read response is an
            # operational problem, not a content mismatch: raising
            # TargetContentMismatch here would trigger a pointless update or
            # prune, so these fail as TestWriteError instead.
            companion_sheet_id = str(companion_sheet.get("sheet_id") or "")
            if not companion_sheet_id:
                raise TestWriteError(
                    f"Target companion sheet {companion['title']!r} in {target_token} "
                    "has no sheet id"
                )
            companion_columns = int(companion_sheet.get("column_count", 0))
            companion_row_count = int(companion_sheet.get("row_count", 0))
            if companion_columns < 1 or companion_row_count < 1:
                raise TestWriteError(
                    f"Target companion sheet {companion['title']!r} in {target_token} reports "
                    f"incomplete grid metadata (rows={companion_row_count}, "
                    f"columns={companion_columns}); Feishu normally reports positive counts "
                    "even for blank tabs"
                )
            # Read the target companion's actual grid (not just the scanned
            # compact range) so stale values outside that range, such as a row
            # or column deleted in the source after an older copy was made,
            # cannot pass verification.
            target_companion = read_compact_grid(
                fetch_range=lambda a1_range: self.cli.csv_get(
                    target_token, companion_sheet_id, a1_range
                ),
                title=str(companion_sheet.get("title") or companion_sheet.get("sheet_name") or ""),
                row_count=companion_row_count,
                column_count=companion_columns,
                description=f"Companion sheet {companion['title']!r} in target {target_token}",
            )
            companion_converted = 0
            if allow_imported_images:
                companion_converted, differences = _compare_rows_allowing_imported_images(
                    companion_local, target_companion.rows
                )
                converted_image_cells += companion_converted
                if differences:
                    row, column, local_value, remote_value = differences[0]
                    raise TargetContentMismatch(
                        f"Target companion sheet {companion['title']} does not match preview CSV: "
                        f"{extracted['style_no']} "
                        f"(first difference at row {row} column {column}: "
                        f"{local_value!r} != {remote_value!r})"
                    )
                range_issue = _imported_image_range_issue(
                    companion_local,
                    companion["copy_range"],
                    target_companion.copy_range,
                )
                if range_issue:
                    raise TargetContentMismatch(
                        f"Target companion sheet {companion['title']} {range_issue}: "
                        f"{extracted['style_no']}"
                    )
            else:
                if target_companion.copy_range != companion["copy_range"]:
                    raise TargetContentMismatch(
                        f"Target companion sheet {companion['title']} has compact range "
                        f"{target_companion.copy_range or '(blank)'} instead of scanned "
                        f"{companion['copy_range'] or '(blank)'}: {extracted['style_no']}"
                    )
                if target_companion.rows != companion_local:
                    raise TargetContentMismatch(
                        f"Target companion sheet {companion['title']} does not match preview CSV: "
                        f"{extracted['style_no']} "
                        f"({_first_row_difference(companion_local, target_companion.rows)})"
                    )
            companion_boundary_row = companion.get("boundary_row")
            if companion_boundary_row is not None:
                # A cropped companion must not keep the boundary row or anything
                # below it; grid equality already catches retained content, and
                # this also rejects a copy whose boundary marker survived.
                boundary_label = normalize_label("裁床要求")
                if any(
                    normalize_label(cell) == boundary_label
                    for row in target_companion.rows
                    for cell in row
                ):
                    raise TargetContentMismatch(
                        f"Boundary label remains in target companion sheet "
                        f"{companion['title']}: {extracted['style_no']}"
                    )
            actual_images = int(companion_sheet.get("float_image_count", 0))
            expected_images = int(companion.get("image_count", 0))
            actual_merged_cells = int(companion_sheet.get("merged_cells_count", 0))
            expected_merged_cells = int(companion.get("merged_cells_count", 0))
            if companion_boundary_row is None:
                # Legacy whole-tab companions keep exact count assertions. A
                # cropped companion's scan-time totals cover the whole source
                # tab and cannot be split at the boundary, so only its retained
                # grid is asserted.
                if actual_images != expected_images:
                    raise TargetContentMismatch(
                        f"Target companion sheet {companion['title']} image count {actual_images} "
                        f"!= scanned {expected_images}: {extracted['style_no']}"
                    )
                if actual_merged_cells != expected_merged_cells:
                    raise TargetContentMismatch(
                        f"Target companion sheet {companion['title']} merged cell count "
                        f"{actual_merged_cells} != scanned {expected_merged_cells}: "
                        f"{extracted['style_no']}"
                    )
            verification.update(
                {
                    "companion_sheet_name": companion_sheet.get("title")
                    or companion_sheet.get("sheet_name"),
                    "companion_verified_range": target_companion.copy_range,
                    "companion_verified_rows": len(target_companion.rows),
                    "companion_merged_cells_count": actual_merged_cells,
                    "companion_image_count": actual_images,
                    "companion_converted_image_cells": companion_converted,
                }
            )
            if companion_boundary_row is not None:
                verification["companion_boundary_row"] = int(companion_boundary_row)
        extra_verifications: list[dict[str, Any]] = []
        if extras:
            extra_verifications = [
                self._verify_extra_sheet(
                    target_token,
                    source_token,
                    extracted,
                    extra,
                    index,
                    item_dir,
                    extra_sheet_list[index],
                    allow_imported_images=allow_imported_images,
                )
                for index, extra in enumerate(extras)
            ]
            verification["extra_sheets"] = extra_verifications
        verification["converted_image_cells"] = converted_image_cells + sum(
            int(entry.get("converted_image_cells", 0)) for entry in extra_verifications
        )
        if name_plan is not None:
            verification["target_sheet_names"] = list(name_plan.target_titles)
        return verification

    def _verify_extra_sheet(
        self,
        target_token: str,
        source_token: str,
        extracted: dict[str, Any],
        extra: dict[str, Any],
        index: int,
        item_dir: Path,
        extra_sheet: dict[str, Any],
        *,
        allow_imported_images: bool = False,
    ) -> dict[str, Any]:
        """Verify one retained extra size tab after the copy is cropped.

        A cropped extra tab is verified over its retained compact grid only:
        stale rows below its 裁床要求 boundary (an old full-page copy) fail on
        the range/cell comparison, and the boundary label must be gone. The
        whole-tab image/merge totals scanned before the crop cannot be split at
        the boundary, so they are reported but only whole-tab companions keep
        exact count assertions. Incomplete target metadata or a malformed read
        response is an operational problem (TestWriteError); only real content
        differences raise TargetContentMismatch, which would otherwise trigger
        a pointless update or prune."""
        extra_sheet_id = str(extra_sheet.get("sheet_id") or "")
        if not extra_sheet_id:
            raise TestWriteError(
                f"Target extra size sheet {extra['title']!r} in {target_token} has no sheet id"
            )
        extra_columns = int(extra_sheet.get("column_count", 0))
        extra_row_count = int(extra_sheet.get("row_count", 0))
        if extra_columns < 1 or extra_row_count < 1:
            raise TestWriteError(
                f"Target extra size sheet {extra['title']!r} in {target_token} reports "
                f"incomplete grid metadata (rows={extra_row_count}, columns={extra_columns}); "
                "Feishu normally reports positive counts even for blank tabs"
            )
        # Read the target tab's actual grid (not just the scanned compact
        # range) so stale values outside that range cannot pass verification.
        target_extra = read_compact_grid(
            fetch_range=lambda a1_range: self.cli.csv_get(target_token, extra_sheet_id, a1_range),
            title=str(extra_sheet.get("title") or extra_sheet.get("sheet_name") or ""),
            row_count=extra_row_count,
            column_count=extra_columns,
            description=f"Extra size sheet {extra['title']!r} in target {target_token}",
        )
        local = _load_csv(item_dir / extra_csv_name(extracted["style_no"], source_token, index))
        converted_image_cells = 0
        if allow_imported_images:
            # Imported workbooks may reformat values (dates, percentages) and
            # turn DISPIMG formulas into blanks or #NAME?; compare with the
            # same tolerance as the primary tab. A trailing converted image
            # may shrink the remote compact range; that is checked separately
            # below instead of requiring range equality up front.
            converted_image_cells, differences = _compare_rows_allowing_imported_images(
                local, target_extra.rows
            )
            if differences:
                row, column, local_value, remote_value = differences[0]
                raise TargetContentMismatch(
                    f"Target extra size sheet {extra['title']} does not match preview CSV: "
                    f"{extracted['style_no']} (first R{row}C{column}: "
                    f"{local_value!r} != {remote_value!r})"
                )
            range_issue = _imported_image_range_issue(
                local, extra["copy_range"], target_extra.copy_range
            )
            if range_issue:
                raise TargetContentMismatch(
                    f"Target extra size sheet {extra['title']} {range_issue}: "
                    f"{extracted['style_no']}"
                )
        else:
            if target_extra.copy_range != extra["copy_range"]:
                raise TargetContentMismatch(
                    f"Target extra size sheet {extra['title']} has compact range "
                    f"{target_extra.copy_range or '(blank)'} instead of scanned "
                    f"{extra['copy_range'] or '(blank)'}: {extracted['style_no']}"
                )
            if target_extra.rows != local:
                raise TargetContentMismatch(
                    f"Target extra size sheet {extra['title']} does not match preview CSV: "
                    f"{extracted['style_no']} "
                    f"({_first_row_difference(local, target_extra.rows)})"
                )
        boundary_row = extra.get("boundary_row")
        if boundary_row is not None:
            # A cropped extra tab must not keep the boundary row or anything
            # below it; grid equality already catches retained content, and
            # this also rejects a copy that only happened to match the compact
            # range while a later row still holds the boundary marker.
            boundary_label = normalize_label("裁床要求")
            if any(
                normalize_label(cell) == boundary_label
                for row in target_extra.rows
                for cell in row
            ):
                raise TargetContentMismatch(
                    f"Boundary label remains in target extra size sheet {extra['title']}: "
                    f"{extracted['style_no']}"
                )
        actual_images = int(extra_sheet.get("float_image_count", 0))
        actual_merged_cells = int(extra_sheet.get("merged_cells_count", 0))
        if boundary_row is None:
            # Whole-tab tabs keep exact count verification. A cropped extra
            # tab's scan-time totals cover the whole source tab and cannot be
            # split at the boundary, so only its retained grid is asserted.
            expected_images = int(extra.get("image_count", 0))
            if actual_images != expected_images:
                raise TargetContentMismatch(
                    f"Target extra size sheet {extra['title']} image count {actual_images} "
                    f"!= scanned {expected_images}: {extracted['style_no']}"
                )
            expected_merged_cells = int(extra.get("merged_cells_count", 0))
            if actual_merged_cells != expected_merged_cells:
                raise TargetContentMismatch(
                    f"Target extra size sheet {extra['title']} merged cell count "
                    f"{actual_merged_cells} != scanned {expected_merged_cells}: "
                    f"{extracted['style_no']}"
                )
        verification = {
            "sheet_name": extra_sheet.get("title") or extra_sheet.get("sheet_name"),
            "verified_range": target_extra.copy_range,
            "verified_rows": len(target_extra.rows),
            "merged_cells_count": actual_merged_cells,
            "image_count": actual_images,
            "converted_image_cells": converted_image_cells,
        }
        if boundary_row is not None:
            verification["boundary_row"] = int(boundary_row)
        return verification


def _sheet_targets(targets: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Keep only real Feishu sheet items.

    Folders and uploaded files that merely share a planned or dated name are
    preserved: they are never verified against, pruned, deleted, or passed to
    workbook/cell APIs as if they were a workbook token.
    """
    return [target for target in targets if str(target.get("type") or "") == "sheet"]


def _versioned_targets(
    existing_by_name: dict[str, list[dict[str, Any]]],
    style_no: str,
) -> list[tuple[str, dict[str, Any]]]:
    """Latest-first dated copies of one style, matched exactly.

    Only names of the form ``<style>尺寸表YYYYMMDD`` (nothing before the style,
    nothing after the date) and only Feishu sheet items qualify. Lookalike
    names with extra text, manual backups and folders are preserved; they are
    never verified against, updated, pruned, or deleted.
    """
    pattern = re.compile(rf"{re.escape(style_no)}尺寸表\d{{8}}")
    matches: list[tuple[str, dict[str, Any]]] = []
    for name, targets in existing_by_name.items():
        if not pattern.fullmatch(name):
            continue
        sheets = _sheet_targets(targets)
        if len(sheets) > 1:
            raise TestWriteError(f"Multiple target files already exist with name: {name}")
        if not sheets:
            continue
        matches.append((name, sheets[0]))
    return sorted(matches, key=lambda row: row[0], reverse=True)


def _plan_version_prune(
    files: list[dict[str, Any]],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Plan one-file-per-style cleanup without deleting anything.

    Only exact ``款号尺寸表YYYYMMDD`` sheet items are considered. A group with
    duplicate same-name files is reported as a conflict and left untouched.
    """
    by_name: dict[str, list[dict[str, Any]]] = {}
    for file in files:
        if str(file.get("type") or "") not in {"sheet", "file"}:
            continue
        by_name.setdefault(str(file.get("name") or ""), []).append(file)

    styles: set[str] = set()
    for name in by_name:
        match = DATED_SIZE_SHEET_NAME.fullmatch(name)
        if match:
            styles.add(match.group(1))

    groups: list[dict[str, Any]] = []
    conflicts: list[dict[str, Any]] = []
    for style_no in sorted(styles):
        try:
            versions = _versioned_targets(by_name, style_no)
        except TestWriteError as exc:
            conflicts.append({"style_no": style_no, "reason": str(exc)})
            continue
        if not versions:
            continue
        keep_name, keep_target = versions[0]
        keep_match = DATED_SIZE_SHEET_NAME.fullmatch(keep_name)
        remove: list[dict[str, Any]] = []
        for version_name, target in versions[1:]:
            version_match = DATED_SIZE_SHEET_NAME.fullmatch(version_name)
            remove.append(
                {
                    "name": version_name,
                    "token": str(target["token"]),
                    "date": version_match.group(2) if version_match else "",
                    "type": str(target.get("type") or "sheet"),
                }
            )
        if not remove:
            continue
        groups.append(
            {
                "style_no": style_no,
                "keep": {
                    "name": keep_name,
                    "token": str(keep_target["token"]),
                    "date": keep_match.group(2) if keep_match else "",
                    "type": str(keep_target.get("type") or "sheet"),
                },
                "remove": remove,
            }
        )
    return groups, conflicts

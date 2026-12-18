from __future__ import annotations

import json
import os
from pathlib import Path
import re
import subprocess
import time
from typing import Any, Iterable


class LarkCLIError(RuntimeError):
    pass


class ReadOnlyLarkCLI:
    """Narrow lark-cli adapter whose command surface contains no write operation."""

    _ALLOWED_PREFIXES = {
        ("drive", "files", "list"),
        ("base", "+record-list"),
        ("sheets", "+workbook-info"),
        ("sheets", "+csv-get"),
        ("sheets", "+cells-search"),
        ("drive", "+download"),
    }

    def __init__(self, identity: str, timeout_seconds: int, retries: int) -> None:
        self.identity = identity
        self.timeout_seconds = timeout_seconds
        self.retries = retries
        self.env = os.environ.copy()
        self.env["LARKSUITE_CLI_NO_UPDATE_NOTIFIER"] = "1"
        self.env["LARKSUITE_CLI_NO_SKILLS_NOTIFIER"] = "1"

    def execute(
        self,
        prefix: tuple[str, ...],
        arguments: Iterable[str],
        *,
        cwd: Path | None = None,
        expect_json: bool = True,
    ) -> dict[str, Any]:
        if prefix not in self._ALLOWED_PREFIXES:
            raise LarkCLIError(f"Blocked non-read command: {' '.join(prefix)}")
        argv = ["lark-cli", *prefix, *arguments, "--as", self.identity]
        last_error = ""
        for attempt in range(self.retries + 1):
            try:
                completed = subprocess.run(
                    argv,
                    cwd=cwd,
                    env=self.env,
                    capture_output=True,
                    text=True,
                    timeout=self.timeout_seconds,
                    check=False,
                )
            except subprocess.TimeoutExpired:
                last_error = f"command timed out after {self.timeout_seconds}s"
            else:
                if completed.returncode == 0:
                    if not expect_json:
                        return {"ok": True}
                    try:
                        payload = json.loads(completed.stdout)
                    except json.JSONDecodeError as exc:
                        # A gateway can return a truncated/HTML/non-JSON body
                        # with exit code 0; treat that as a transient command
                        # failure and retry it inside the same retry budget.
                        last_error = (
                            f"invalid json response from {' '.join(prefix)}: {exc}"
                        )
                    else:
                        if payload.get("ok", True):
                            return payload
                        error = payload.get("error", {})
                        last_error = str(
                            error.get("message") or error or "unknown lark-cli error"
                        )
                        if not self._is_transient(last_error):
                            raise LarkCLIError(last_error)
                else:
                    last_error = completed.stderr.strip() or completed.stdout.strip()
                    if not self._is_transient(last_error):
                        raise LarkCLIError(last_error or f"lark-cli exited {completed.returncode}")
            if attempt < self.retries:
                time.sleep(min(2**attempt, 4))
        raise LarkCLIError(last_error)

    _TRANSIENT_STATUS = re.compile(
        r"(?<![A-Za-z0-9_-])(?:429|502|503|504)(?![A-Za-z0-9_-])"
    )
    _TRANSIENT_INVALID_RESPONSE = re.compile(
        r"\binvalid[\s_-]+(?:json(?:[\s_-]+response)?|response)\b",
        re.IGNORECASE,
    )

    @classmethod
    def _is_transient(cls, message: str) -> bool:
        value = message.lower()
        if any(
            token in value
            for token in (
                "timeout",
                "timed out",
                "rate limit",
                "temporarily",
                "network",
                "bad gateway",
                "gateway timeout",
                "service unavailable",
            )
        ):
            return True
        return bool(
            cls._TRANSIENT_STATUS.search(message)
            or cls._TRANSIENT_INVALID_RESPONSE.search(message)
        )

    def list_folder(self, folder_token: str) -> list[dict[str, Any]]:
        files: list[dict[str, Any]] = []
        page_token = ""
        missing_page_token_retries = 0
        while True:
            params: dict[str, Any] = {"folder_token": folder_token, "page_size": 200}
            if page_token:
                params["page_token"] = page_token
            payload = self.execute(
                ("drive", "files", "list"),
                ["--params", json.dumps(params, ensure_ascii=False), "--format", "json"],
            )
            data = payload.get("data", {})
            files.extend(data.get("files", []))
            if not data.get("has_more"):
                return files
            next_token = str(data.get("next_page_token") or "")
            if not next_token:
                missing_page_token_retries += 1
                if missing_page_token_retries >= 3:
                    raise LarkCLIError(f"Pagination blocked for folder {folder_token}: next_page_token missing")
                continue
            page_token = next_token
            missing_page_token_retries = 0

    def list_base_records(
        self,
        base_token: str,
        table_id: str,
        view_id: str,
        fields: list[str],
    ) -> list[list[Any]]:
        rows: list[list[Any]] = []
        offset = 0
        while True:
            args = [
                "--base-token", base_token,
                "--table-id", table_id,
                "--limit", "200",
                "--offset", str(offset),
                "--format", "json",
            ]
            if view_id:
                args.extend(["--view-id", view_id])
            for field in fields:
                args.extend(["--field-id", field])
            payload = self.execute(("base", "+record-list"), args)
            data = payload.get("data", {})
            page = data.get("data", [])
            returned_fields = [str(value) for value in data.get("fields", [])]
            if returned_fields != fields:
                raise LarkCLIError(f"Unexpected Base field order: {returned_fields!r}")
            rows.extend(page)
            if not data.get("has_more"):
                return rows
            if not page:
                raise LarkCLIError("Base pagination returned has_more=true with an empty page")
            offset += len(page)

    def workbook_info(self, spreadsheet_token: str) -> dict[str, Any]:
        return self.execute(
            ("sheets", "+workbook-info"),
            ["--spreadsheet-token", spreadsheet_token, "--format", "json"],
        ).get("data", {})

    def csv_get(self, spreadsheet_token: str, sheet_id: str, a1_range: str) -> dict[str, Any]:
        return self.execute(
            ("sheets", "+csv-get"),
            [
                "--spreadsheet-token", spreadsheet_token,
                "--sheet-id", sheet_id,
                "--range", a1_range,
                "--max-chars", "500000",
                "--format", "json",
            ],
        ).get("data", {})

    def cells_search(self, spreadsheet_token: str, sheet_id: str, value: str) -> dict[str, Any]:
        return self.execute(
            ("sheets", "+cells-search"),
            [
                "--spreadsheet-token", spreadsheet_token,
                "--sheet-id", sheet_id,
                "--find", value,
                "--format", "json",
            ],
        ).get("data", {})

    def download_file(self, file_token: str, destination_dir: Path, filename: str) -> Path:
        destination_dir.mkdir(parents=True, exist_ok=True)
        self.execute(
            ("drive", "+download"),
            ["--file-token", file_token, "--output", filename, "--overwrite", "--format", "json"],
            cwd=destination_dir,
        )
        output = destination_dir / filename
        if not output.is_file():
            raise LarkCLIError(f"Download reported success but file is missing: {output}")
        return output

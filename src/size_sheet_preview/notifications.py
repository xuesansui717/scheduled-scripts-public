from __future__ import annotations

import json
import hashlib
import os
import subprocess
import uuid
from typing import Any


class NotificationError(RuntimeError):
    pass


def is_unavailable_recipient_error(error: Exception | str) -> bool:
    """Return whether Feishu reports that the bot cannot reach this user."""

    return "bot has no availability to this user" in str(error).lower()


class FeishuNotifier:
    """Send narrowly-scoped test status messages as the Feishu bot."""

    def __init__(self, timeout_seconds: int = 60) -> None:
        self.timeout_seconds = timeout_seconds

    def send_to_user(
        self,
        user_id: str,
        text: str,
        *,
        markdown: bool = False,
        idempotency_key: str | None = None,
    ) -> dict[str, Any]:
        if not user_id:
            raise NotificationError("通知目标不能为空")
        content_flag = "--markdown" if markdown else "--text"
        if idempotency_key:
            digest = hashlib.sha256(idempotency_key.encode("utf-8")).hexdigest()[:32]
            request_key = f"size-sheet-{digest}"
        else:
            request_key = f"size-sheet-test-{uuid.uuid4().hex}"
        completed = subprocess.run(
            [
                "lark-cli",
                "im",
                "+messages-send",
                "--user-id",
                user_id,
                content_flag,
                text,
                "--as",
                "bot",
                "--idempotency-key",
                request_key,
            ],
            capture_output=True,
            text=True,
            timeout=self.timeout_seconds,
            check=False,
            env={
                **os.environ,
                "LARKSUITE_CLI_NO_UPDATE_NOTIFIER": "1",
                "LARKSUITE_CLI_NO_SKILLS_NOTIFIER": "1",
            },
        )
        stream = completed.stdout if completed.stdout.strip() else completed.stderr
        try:
            payload = json.loads(stream)
        except json.JSONDecodeError as exc:
            raise NotificationError(stream.strip() or f"lark-cli exited {completed.returncode}") from exc
        if completed.returncode != 0 or not payload.get("ok", False):
            error = payload.get("error", {})
            raise NotificationError(str(error.get("message") or error or payload))
        return payload

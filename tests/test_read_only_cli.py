from __future__ import annotations

import json
import subprocess
import unittest
from unittest.mock import patch

from size_sheet_preview.lark_cli import LarkCLIError, ReadOnlyLarkCLI


class ReadOnlyCLITests(unittest.TestCase):
    def test_write_command_is_blocked_before_subprocess(self) -> None:
        client = ReadOnlyLarkCLI("user", 1, 0)
        with self.assertRaises(LarkCLIError):
            client.execute(("sheets", "+workbook-create"), ["--title", "blocked"])

    def test_transient_http_and_parse_errors_are_recognized(self) -> None:
        for message in (
            "failed to parse TAT response (HTTP 502): invalid character '<'",
            "HTTP 503 Service Unavailable",
            "HTTP 504 Gateway Timeout",
            "bad gateway",
            "invalid_response from upstream",
            "invalid json response",
        ):
            with self.subTest(message=message):
                self.assertTrue(ReadOnlyLarkCLI._is_transient(message))

    def test_transient_status_matching_uses_boundaries(self) -> None:
        for message in (
            "HTTP 502",
            "status 503",
            "502 Bad Gateway",
            "429 rate limit",
        ):
            with self.subTest(message=message):
                self.assertTrue(ReadOnlyLarkCLI._is_transient(message))

    def test_non_transient_business_errors_are_not_retried_classification(self) -> None:
        for message in (
            "permission denied",
            "token expired",
            "spreadsheet not found",
            "open_id ou_15023 not found",
            "sheet token sp502abc invalid",
            "invalid json_field value in business cell",
        ):
            with self.subTest(message=message):
                self.assertFalse(ReadOnlyLarkCLI._is_transient(message))

    def test_http_502_is_retried_then_succeeds(self) -> None:
        client = ReadOnlyLarkCLI("user", 5, retries=1)
        responses = [
            subprocess.CompletedProcess(
                ["lark-cli"],
                returncode=0,
                stdout=json.dumps(
                    {
                        "ok": False,
                        "error": {
                            "message": "failed to parse TAT response (HTTP 502): invalid character '<'"
                        },
                    }
                ),
                stderr="",
            ),
            subprocess.CompletedProcess(
                ["lark-cli"],
                returncode=0,
                stdout=json.dumps({"ok": True, "data": {"revision": "1"}}),
                stderr="",
            ),
        ]
        with (
            patch("size_sheet_preview.lark_cli.subprocess.run", side_effect=responses) as run,
            patch("size_sheet_preview.lark_cli.time.sleep") as sleep,
        ):
            payload = client.execute(("sheets", "+workbook-info"), ["--spreadsheet-token", "t"])
        self.assertEqual(payload["data"]["revision"], "1")
        self.assertEqual(run.call_count, 2)
        sleep.assert_called_once()

    def test_invalid_json_stdout_is_retried_then_succeeds(self) -> None:
        client = ReadOnlyLarkCLI("user", 5, retries=1)
        responses = [
            subprocess.CompletedProcess(
                ["lark-cli"],
                returncode=0,
                stdout="<html>truncated upstream response",
                stderr="",
            ),
            subprocess.CompletedProcess(
                ["lark-cli"],
                returncode=0,
                stdout=json.dumps({"ok": True, "data": {"revision": "2"}}),
                stderr="",
            ),
        ]
        with (
            patch("size_sheet_preview.lark_cli.subprocess.run", side_effect=responses) as run,
            patch("size_sheet_preview.lark_cli.time.sleep") as sleep,
        ):
            payload = client.execute(("sheets", "+workbook-info"), ["--spreadsheet-token", "t"])
        self.assertEqual(payload["data"]["revision"], "2")
        self.assertEqual(run.call_count, 2)
        sleep.assert_called_once()

    def test_invalid_json_stdout_exhausts_retries_and_raises(self) -> None:
        client = ReadOnlyLarkCLI("user", 5, retries=1)
        response = subprocess.CompletedProcess(
            ["lark-cli"],
            returncode=0,
            stdout="not json at all",
            stderr="",
        )
        with (
            patch("size_sheet_preview.lark_cli.subprocess.run", return_value=response) as run,
            patch("size_sheet_preview.lark_cli.time.sleep") as sleep,
        ):
            with self.assertRaisesRegex(LarkCLIError, "invalid json response"):
                client.execute(("sheets", "+workbook-info"), ["--spreadsheet-token", "t"])
        self.assertEqual(run.call_count, 2)
        sleep.assert_called_once()

    def test_non_transient_error_is_not_retried(self) -> None:
        client = ReadOnlyLarkCLI("user", 5, retries=2)
        response = subprocess.CompletedProcess(
            ["lark-cli"],
            returncode=0,
            stdout=json.dumps({"ok": False, "error": {"message": "permission denied"}}),
            stderr="",
        )
        with (
            patch("size_sheet_preview.lark_cli.subprocess.run", return_value=response) as run,
            patch("size_sheet_preview.lark_cli.time.sleep") as sleep,
        ):
            with self.assertRaisesRegex(LarkCLIError, "permission denied"):
                client.execute(("sheets", "+workbook-info"), ["--spreadsheet-token", "t"])
        self.assertEqual(run.call_count, 1)
        sleep.assert_not_called()


if __name__ == "__main__":
    unittest.main()

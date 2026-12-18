from __future__ import annotations

import os
from pathlib import Path
from unittest.mock import patch
import unittest

from size_sheet_preview.config import load_config
from size_sheet_preview.runtime_config import DatabaseSettings


class RuntimeConfigTests(unittest.TestCase):
    def test_auto_backend_falls_back_to_sqlite_without_database_name(self) -> None:
        with patch.dict(
            os.environ,
            {
                "STATE_BACKEND": "auto",
                "PGDATABASE": "",
                "PGUSER": "size_sheet_user",
            },
            clear=True,
        ):
            settings = DatabaseSettings.from_environment()
        self.assertEqual(settings.backend, "sqlite")

    def test_auto_backend_uses_postgres_when_required_identity_is_present(self) -> None:
        with patch.dict(
            os.environ,
            {
                "STATE_BACKEND": "auto",
                "PGDATABASE": "scheduled_jobs",
                "PGUSER": "size_sheet_user",
            },
            clear=True,
        ):
            settings = DatabaseSettings.from_environment()
        self.assertEqual(settings.backend, "postgres")

    def test_lark_identity_can_be_overridden_for_server_bot(self) -> None:
        with patch.dict(os.environ, {"LARK_IDENTITY": "bot"}, clear=False):
            config = load_config(Path("config/size-sheet-preview.toml"))
        self.assertEqual(config.identity, "bot")

    def test_invalid_lark_identity_is_rejected(self) -> None:
        with patch.dict(os.environ, {"LARK_IDENTITY": "unknown"}, clear=False):
            with self.assertRaisesRegex(ValueError, "user.*bot"):
                load_config(Path("config/size-sheet-preview.toml"))

    def test_concurrency_can_be_reduced_for_small_server(self) -> None:
        with patch.dict(os.environ, {"SIZE_SHEET_CONCURRENCY": "1"}, clear=False):
            config = load_config(Path("config/size-sheet-preview.toml"))
        self.assertEqual(config.concurrency, 1)

    def test_shared_styles_declare_the_same_current_source_token(self) -> None:
        config = load_config(Path("config/size-sheet-preview.toml"))
        priority = config.source.style_source_priority
        self.assertEqual(set(priority), {"YSW409", "YSW416", "YSW418"})
        self.assertTrue(all(token.strip() for token in priority.values()))
        self.assertEqual(len(set(priority.values())), 1)


if __name__ == "__main__":
    unittest.main()

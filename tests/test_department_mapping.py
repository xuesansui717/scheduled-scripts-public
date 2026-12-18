from __future__ import annotations

from types import SimpleNamespace
import unittest

from size_sheet_preview.feishu_reader import FeishuReader


class _Config:
    department_base = SimpleNamespace(
        base_token="base",
        table_id="main",
        view_id="main-view",
        supplementary_tables=(
            SimpleNamespace(table_id="supplement", view_id="supplement-view"),
        ),
        style_field="款号",
        department_field="运营部门",
        source_id_field="SourceID",
    )
    source = SimpleNamespace(sheet_aliases=("尺寸&工艺",))


class _CLI:
    def __init__(self) -> None:
        self.calls: list[tuple[str, str]] = []
        self.field_calls: list[list[str]] = []

    def list_base_records(self, base_token, table_id, view_id, fields):
        self.calls.append((table_id, view_id))
        self.field_calls.append(fields)
        if table_id == "main":
            return [
                ["YP639", ["运营三部（女装2部）"]],
                ["EMPTY01", []],
            ]
        return [
            ["YP639", ["运营五部（女装3部）"]],
            ["HZ5078", ["运营二部（童装2部）"]],
            ["EMPTY01", ["运营一部（童装1部）"]],
        ]


class DepartmentMappingTests(unittest.TestCase):
    def test_main_table_wins_and_supplement_fills_missing_styles(self) -> None:
        cli = _CLI()

        mapping = FeishuReader(_Config(), cli).department_mapping()

        self.assertEqual(mapping["YP639"], ["运营三部（女装2部）"])
        self.assertEqual(mapping["HZ5078"], ["运营二部（童装2部）"])
        self.assertEqual(mapping["EMPTY01"], ["运营一部（童装1部）"])
        self.assertEqual(
            cli.calls,
            [("main", "main-view"), ("supplement", "supplement-view")],
        )
        self.assertEqual(cli.field_calls, [["款号", "运营部门"], ["款号", "运营部门"]])


if __name__ == "__main__":
    unittest.main()

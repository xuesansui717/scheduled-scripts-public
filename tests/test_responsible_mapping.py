from __future__ import annotations

import unittest

from size_sheet_preview.feishu_reader import FeishuReader


class _Config:
    class _Base:
        base_token = "base"
        table_id = "main"
        view_id = "view"
        style_field = "款号"
        operator_field = "运营"
        responsible_mapping_table_id = "table"
        responsible_mapping_department_field = "部门"
        responsible_mapping_person_field = "负责人"

    department_base = _Base()

    class _Source:
        sheet_aliases = ("尺寸&工艺",)

    source = _Source()


class _CLI:
    def list_base_records(self, *args):
        return [["运营二部（童装2部）", [{"id": "ou_123", "name": "负责人A"}]]]


class ResponsibleMappingTests(unittest.TestCase):
    def test_reads_open_id_from_user_field(self) -> None:
        mapping = FeishuReader(_Config(), _CLI()).responsible_mapping()
        person = mapping["运营二部（童装2部）"][0]
        self.assertEqual((person.open_id, person.name), ("ou_123", "负责人A"))

    def test_reads_operator_people_by_style(self) -> None:
        class OperatorCLI:
            def list_base_records(self, *args):
                return [["HZ5078", [{"id": "ou_456", "name": "运营A"}]]]

        mapping = FeishuReader(_Config(), OperatorCLI()).operator_mapping()
        person = mapping["HZ5078"][0]
        self.assertEqual((person.open_id, person.name), ("ou_456", "运营A"))


if __name__ == "__main__":
    unittest.main()

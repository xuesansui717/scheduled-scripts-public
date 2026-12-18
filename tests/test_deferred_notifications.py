from __future__ import annotations

from datetime import datetime
import json
from pathlib import Path
import tempfile
import unittest
from zoneinfo import ZoneInfo

from size_sheet_preview.cli import _format_deferred_notification
from size_sheet_preview.deferred_notifications import collect_manifest_notifications
from size_sheet_preview.models import ResponsiblePerson
from size_sheet_preview.notifications import is_unavailable_recipient_error


class DeferredNotificationTests(unittest.TestCase):
    def test_recognizes_unavailable_recipient_error(self) -> None:
        self.assertTrue(
            is_unavailable_recipient_error("Bot has NO availability to this user.")
        )
        self.assertFalse(is_unavailable_recipient_error("request timed out"))

    def test_uses_actual_department_people_and_includes_target_path(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            manifest_dir = Path(directory)
            manifest = {
                "department": "运营二部（童装2部）",
                "items": [
                    {
                        "status": "created",
                        "style_no": "HZ5078",
                        "target_token": "sheet-1",
                        "target_name": "HZ5078尺寸表20260723",
                        "target_url": "https://example.feishu.cn/sheets/sheet-1",
                    },
                    {
                        "status": "unchanged_verified",
                        "style_no": "HZ7003",
                        "target_token": "sheet-2",
                        "target_name": "HZ7003尺寸表20260723",
                        "target_url": "https://example.feishu.cn/sheets/sheet-2",
                    },
                ],
            }
            (manifest_dir / "20260723T031000-test-write.json").write_text(
                json.dumps(manifest, ensure_ascii=False),
                encoding="utf-8",
            )

            collection = collect_manifest_notifications(
                manifest_dir,
                responsible_mapping={
                    "运营二部（童装2部）": [
                        ResponsiblePerson(open_id="ou_actual", name="实际负责人")
                    ]
                },
                not_before=datetime(2026, 7, 22, 11, 0, tzinfo=ZoneInfo("Asia/Shanghai")),
                timezone="Asia/Shanghai",
            )

        self.assertEqual(len(collection.candidates), 1)
        candidate = collection.candidates[0]
        self.assertEqual((candidate.user_id, candidate.user_name), ("ou_actual", "实际负责人"))
        self.assertEqual(
            candidate.target_path,
            "尺寸表/运营二部（童装2部）/HZ5078尺寸表20260723",
        )
        message = _format_deferred_notification(candidate.__dict__)
        self.assertIn(f"路径：{candidate.target_path}", message)
        self.assertIn("[打开尺码表]", message)

    def test_also_notifies_operator_and_deduplicates_same_person(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            manifest_dir = Path(directory)
            payload = {
                "department": "运营二部（童装2部）",
                "items": [
                    {
                        "status": "updated",
                        "style_no": "HZ5078",
                        "target_token": "sheet-1",
                        "target_name": "HZ5078尺寸表20260723",
                        "target_url": "https://example.feishu.cn/sheets/sheet-1",
                    }
                ],
            }
            (manifest_dir / "20260723T031000-test-write.json").write_text(
                json.dumps(payload, ensure_ascii=False),
                encoding="utf-8",
            )
            collection = collect_manifest_notifications(
                manifest_dir,
                responsible_mapping={
                    "运营二部（童装2部）": [
                        ResponsiblePerson(open_id="ou_same", name="部门负责人")
                    ]
                },
                operator_mapping={
                    "HZ5078": [
                        ResponsiblePerson(open_id="ou_same", name="部门负责人"),
                        ResponsiblePerson(open_id="ou_operator", name="运营人员"),
                    ]
                },
                not_before=datetime(2026, 7, 22, 11, 0, tzinfo=ZoneInfo("Asia/Shanghai")),
                timezone="Asia/Shanghai",
            )

        self.assertEqual(
            {candidate.user_id for candidate in collection.candidates},
            {"ou_same", "ou_operator"},
        )

    def test_skips_old_manifests_and_reports_missing_responsible(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            manifest_dir = Path(directory)
            payload = {
                "department": "未配置部门",
                "items": [
                    {
                        "status": "updated",
                        "style_no": "YP639",
                        "target_token": "sheet-1",
                        "target_name": "YP639尺寸表20260723",
                        "target_url": "https://example.feishu.cn/sheets/sheet-1",
                    }
                ],
            }
            (manifest_dir / "20260722T030000-test-write.json").write_text(
                json.dumps(payload, ensure_ascii=False),
                encoding="utf-8",
            )
            (manifest_dir / "20260723T030000-test-write.json").write_text(
                json.dumps(payload, ensure_ascii=False),
                encoding="utf-8",
            )

            collection = collect_manifest_notifications(
                manifest_dir,
                responsible_mapping={},
                not_before=datetime(2026, 7, 22, 11, 0, tzinfo=ZoneInfo("Asia/Shanghai")),
                timezone="Asia/Shanghai",
            )

        self.assertEqual(collection.candidates, [])
        self.assertEqual(
            collection.missing_responsible,
            [
                {
                    "department": "未配置部门",
                    "style_no": "YP639",
                    "target_name": "YP639尺寸表20260723",
                }
            ],
        )


if __name__ == "__main__":
    unittest.main()

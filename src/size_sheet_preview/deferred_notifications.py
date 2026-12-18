from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
import json
from pathlib import Path
import re
from zoneinfo import ZoneInfo

from .models import ResponsiblePerson


MANIFEST_STAMP = re.compile(r"^(?P<stamp>\d{8}T\d{6})-test-write\.json$")


@dataclass(frozen=True)
class NotificationCandidate:
    idempotency_key: str
    user_id: str
    user_name: str
    department: str
    style_no: str
    target_name: str
    target_url: str
    target_token: str
    target_path: str
    source_manifest: str
    created_at: str


@dataclass(frozen=True)
class NotificationCollection:
    candidates: list[NotificationCandidate]
    missing_responsible: list[dict[str, str]]


def collect_manifest_notifications(
    manifest_dir: Path,
    *,
    responsible_mapping: dict[str, list[ResponsiblePerson]],
    operator_mapping: dict[str, list[ResponsiblePerson]] | None = None,
    not_before: datetime,
    timezone: str,
    root_title: str = "尺寸表",
) -> NotificationCollection:
    if not manifest_dir.is_dir():
        return NotificationCollection([], [])

    zone = ZoneInfo(timezone)
    cutoff = not_before.astimezone(zone)
    candidates: dict[str, NotificationCandidate] = {}
    missing_responsible: list[dict[str, str]] = []
    operator_mapping = operator_mapping or {}
    for path in sorted(manifest_dir.glob("*-test-write.json")):
        match = MANIFEST_STAMP.fullmatch(path.name)
        if not match:
            continue
        created = datetime.strptime(match.group("stamp"), "%Y%m%dT%H%M%S").replace(tzinfo=zone)
        if created < cutoff:
            continue
        payload = json.loads(path.read_text(encoding="utf-8"))
        department = str(payload.get("department") or "").strip()
        responsible_people = responsible_mapping.get(department, [])
        for row in payload.get("items", []):
            if row.get("status") not in {"created", "updated"}:
                continue
            target_token = str(row.get("target_token") or "").strip()
            target_url = str(row.get("target_url") or "").strip()
            target_name = str(row.get("target_name") or "").strip()
            if not target_token or not target_url or not target_name:
                continue
            style_no = str(row.get("style_no") or target_name).strip()
            recipients: list[ResponsiblePerson] = []
            known_ids: set[str] = set()
            for person in responsible_people + operator_mapping.get(style_no, []):
                if person.open_id not in known_ids:
                    known_ids.add(person.open_id)
                    recipients.append(person)
            if not recipients:
                missing_responsible.append(
                    {
                        "department": department,
                        "style_no": style_no,
                        "target_name": target_name,
                    }
                )
                continue
            target_path = f"{root_title}/{department}/{target_name}"
            for person in recipients:
                idempotency_key = f"{person.open_id}:{target_token}"
                candidates.setdefault(
                    idempotency_key,
                    NotificationCandidate(
                        idempotency_key=idempotency_key,
                        user_id=person.open_id,
                        user_name=person.name,
                        department=department,
                        style_no=style_no,
                        target_name=target_name,
                        target_url=target_url,
                        target_token=target_token,
                        target_path=target_path,
                        source_manifest=str(path),
                        created_at=created.isoformat(),
                    ),
                )
    return NotificationCollection(list(candidates.values()), missing_responsible)

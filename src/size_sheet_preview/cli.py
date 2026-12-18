from __future__ import annotations

import argparse
from contextlib import closing
from datetime import datetime
import json
import logging
import os
from pathlib import Path
import sys
import time
from zoneinfo import ZoneInfo

from .config import load_config
from .deferred_notifications import collect_manifest_notifications
from .feishu_reader import FeishuReader
from .lark_cli import ReadOnlyLarkCLI
from .postgres_state import PostgreSQLSnapshotStore
from .runtime_config import DatabaseSettings, load_environment
from .service import PreviewService
from .ssh_tunnel import SSHTunnel
from .test_writer import DepartmentTestWriter, TestWriteLarkCLI, _plan_version_prune
from .notifications import (
    FeishuNotifier,
    NotificationError,
    is_unavailable_recipient_error,
)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Generate a read-only Feishu size-sheet review report")
    subparsers = parser.add_subparsers(dest="command", required=True)
    scan = subparsers.add_parser("scan", help="Read Feishu sources and generate local preview reports")
    scan.add_argument(
        "--config",
        type=Path,
        default=Path(os.getenv("SIZE_SHEET_CONFIG", "config/size-sheet-preview.toml")),
    )
    scan.add_argument(
        "--state-db",
        type=Path,
        default=Path(os.getenv("SIZE_SHEET_STATE_DB", "data/size-sheet-preview.sqlite3")),
    )
    scan.add_argument(
        "--report-dir",
        type=Path,
        default=Path(os.getenv("SIZE_SHEET_REPORT_DIR", "reports")),
    )
    scan.add_argument("--source-token", action="append", default=[], help="Only scan this source token; repeatable")
    scan.add_argument("--max-items", type=int, help="Limit selected files for a development smoke test")
    scan.add_argument("--log-level", default=os.getenv("LOG_LEVEL", "INFO"))
    write = subparsers.add_parser("write-test", help="Copy approved department sheets into a test folder")
    write.add_argument("--config", type=Path, default=Path("config/size-sheet-preview.toml"))
    write.add_argument("--report", type=Path, required=True)
    write.add_argument("--department", required=True)
    write.add_argument("--target-folder-token", required=True)
    write.add_argument("--expected-folder-title", required=True)
    write.add_argument("--manifest-dir", type=Path, default=Path("reports/test-writes"))
    write.add_argument("--max-items", type=int, default=3)
    write.add_argument("--notify-user-id", default=os.getenv("TEST_NOTIFY_USER_ID", ""))
    write.add_argument("--notify", action="store_true", help="测试完成后用机器人通知指定用户")
    write.add_argument("--confirm-test-write", action="store_true", required=True)
    write.add_argument("--log-level", default=os.getenv("LOG_LEVEL", "INFO"))
    run_test = subparsers.add_parser("run-test", help="扫描后自动写入测试文件夹（正式目录不会写入）")
    run_test.add_argument("--config", type=Path, default=Path(os.getenv("SIZE_SHEET_CONFIG", "config/size-sheet-preview.toml")))
    run_test.add_argument("--state-db", type=Path, default=Path(os.getenv("SIZE_SHEET_STATE_DB", "data/size-sheet-preview.sqlite3")))
    run_test.add_argument("--report-dir", type=Path, default=Path(os.getenv("SIZE_SHEET_REPORT_DIR", "reports")))
    run_test.add_argument("--department", required=True)
    run_test.add_argument("--target-folder-token", required=True)
    run_test.add_argument("--expected-folder-title", required=True)
    run_test.add_argument("--manifest-dir", type=Path, default=Path("reports/test-writes"))
    run_test.add_argument("--max-items", type=int, default=3)
    run_test.add_argument("--notify-user-id", default=os.getenv("TEST_NOTIFY_USER_ID", ""))
    run_test.add_argument("--confirm-test-write", action="store_true", required=True)
    run_test.add_argument("--log-level", default=os.getenv("LOG_LEVEL", "INFO"))
    sync_root = subparsers.add_parser(
        "sync-test-root",
        help="将报告中的全部有效在线尺码表按部门同步到测试根目录",
    )
    sync_root.add_argument("--config", type=Path, default=Path(os.getenv("SIZE_SHEET_CONFIG", "config/size-sheet-preview.toml")))
    sync_root.add_argument("--report", type=Path, required=True)
    sync_root.add_argument("--expected-root-title", default="尺寸表")
    sync_root.add_argument("--manifest-dir", type=Path, default=Path("reports/test-root-sync"))
    sync_root.add_argument("--notify-user-id", default=os.getenv("TEST_NOTIFY_USER_ID", ""))
    sync_root.add_argument("--confirm-test-write", action="store_true", required=True)
    sync_root.add_argument(
        "--repair-existing",
        action="store_true",
        help="显式修复测试目录中同名但工作表结构异常的已有副本",
    )
    sync_root.add_argument("--log-level", default=os.getenv("LOG_LEVEL", "INFO"))
    prune_root = subparsers.add_parser(
        "prune-test-root",
        help="删除测试目录中同款号的历史版本，只保留最新日期版本",
    )
    prune_root.add_argument(
        "--config",
        type=Path,
        default=Path(os.getenv("SIZE_SHEET_CONFIG", "config/size-sheet-preview.toml")),
    )
    prune_root.add_argument("--expected-root-title", default="尺寸表")
    prune_root.add_argument("--manifest-dir", type=Path, default=Path("reports/test-root-prune"))
    prune_root.add_argument("--dry-run", action="store_true", help="只输出清单，不删除任何文件")
    prune_root.add_argument("--confirm-prune", action="store_true", help="实际删除必须显式确认")
    prune_root.add_argument("--log-level", default=os.getenv("LOG_LEVEL", "INFO"))
    notify_pending = subparsers.add_parser(
        "notify-pending",
        help="读取测试同步清单，在指定时段向实际部门负责人发送待通知尺寸表",
    )
    notify_pending.add_argument(
        "--config",
        type=Path,
        default=Path(os.getenv("SIZE_SHEET_CONFIG", "config/size-sheet-preview.toml")),
    )
    notify_pending.add_argument(
        "--manifest-dir",
        type=Path,
        default=Path(os.getenv("DAILY_NOTIFY_MANIFEST_DIR", "reports/test-root-sync")),
    )
    notify_pending.add_argument(
        "--not-before",
        default=os.getenv("DAILY_NOTIFY_NOT_BEFORE", ""),
        required=not bool(os.getenv("DAILY_NOTIFY_NOT_BEFORE", "")),
    )
    notify_pending.add_argument(
        "--root-title",
        default=os.getenv("DAILY_EXPECTED_TEST_ROOT_TITLE", "尺寸表"),
    )
    notify_pending.add_argument("--limit", type=int, default=500)
    notify_pending.add_argument("--log-level", default=os.getenv("LOG_LEVEL", "INFO"))
    db_check = subparsers.add_parser("db-check", help="检查 PostgreSQL 和 SSH 隧道连通性，不建表")
    db_check.add_argument("--log-level", default=os.getenv("LOG_LEVEL", "INFO"))
    db_init = subparsers.add_parser("db-init", help="在已存在的 PostgreSQL 数据库中初始化项目 schema 和表")
    db_init.add_argument("--log-level", default=os.getenv("LOG_LEVEL", "INFO"))
    return parser


def main(argv: list[str] | None = None) -> int:
    load_environment()
    args = build_parser().parse_args(argv)
    logging.basicConfig(
        level=getattr(logging, str(args.log_level).upper(), logging.INFO),
        format="%(asctime)s %(levelname)s %(name)s %(message)s",
    )
    if args.command == "write-test":
        if not args.confirm_test_write:
            raise RuntimeError("测试写入必须显式提供 --confirm-test-write")
        try:
            config = load_config(args.config)
            writer = DepartmentTestWriter(
                TestWriteLarkCLI(identity=config.identity, timeout_seconds=config.command_timeout_seconds),
                config.tenant_domain,
                config.timezone,
            )
            manifest, results = writer.write(
                args.report,
                args.department,
                args.target_folder_token,
                args.expected_folder_title,
                args.manifest_dir,
                max_items=args.max_items,
            )
            notification = None
            if args.notify:
                notification = _notify_updated_results(args.notify_user_id, args.department, results)
        except Exception as exc:
            logging.getLogger(__name__).exception("Test write failed")
            print(json.dumps({"ok": False, "error": str(exc)}, ensure_ascii=False), file=sys.stderr)
            return 1
        print(
            json.dumps(
                {"ok": True, "items": len(results), "manifest": str(manifest), "notification": notification},
                ensure_ascii=False,
            )
        )
        return 0
    if args.command == "run-test":
        command_started = time.perf_counter()
        if not args.confirm_test_write:
            print(json.dumps({"ok": False, "error": "测试写入必须显式提供 --confirm-test-write"}, ensure_ascii=False), file=sys.stderr)
            return 1
        try:
            config = load_config(args.config)
            database = DatabaseSettings.from_environment()
            if database.backend == "postgres":
                database.validate_postgres()
                with SSHTunnel(database.ssh):
                    store = PostgreSQLSnapshotStore(database)
                    service = PreviewService(config, args.state_db, args.report_dir, store=store)
                    try:
                        health = store.health()
                        if not health["initialized"]:
                            raise RuntimeError(f"数据库 schema {database.schema} 尚未初始化，请先执行 db-init")
                        run, json_path, markdown_path = service.scan()
                    finally:
                        service.close()
            else:
                service = PreviewService(config, args.state_db, args.report_dir)
                try:
                    run, json_path, markdown_path = service.scan()
                finally:
                    service.close()
            writer = DepartmentTestWriter(
                TestWriteLarkCLI(identity=config.identity, timeout_seconds=config.command_timeout_seconds),
                config.tenant_domain,
                config.timezone,
            )
            manifest, results = writer.write(
                json_path,
                args.department,
                args.target_folder_token,
                args.expected_folder_title,
                args.manifest_dir,
                max_items=args.max_items,
            )
            notification = None
            if args.notify_user_id:
                notification = _notify_updated_results(args.notify_user_id, args.department, results)
        except Exception as exc:
            logging.getLogger(__name__).exception("Automated test run failed")
            print(json.dumps({"ok": False, "error": str(exc)}, ensure_ascii=False), file=sys.stderr)
            return 1
        print(
            json.dumps(
                {
                    "ok": True,
                    "run_id": run.run_id,
                    "json_report": str(json_path),
                    "markdown_report": str(markdown_path),
                    "manifest": str(manifest),
                    "items": len(results),
                    "results": results,
                    "total_elapsed_seconds": round(time.perf_counter() - command_started, 3),
                    "notification": notification,
                },
                ensure_ascii=False,
            )
        )
        return 0
    if args.command == "sync-test-root":
        if not args.confirm_test_write:
            print(json.dumps({"ok": False, "error": "测试写入必须显式提供 --confirm-test-write"}, ensure_ascii=False), file=sys.stderr)
            return 1
        command_started = time.perf_counter()
        try:
            config = load_config(args.config)
            cli = TestWriteLarkCLI(identity=config.identity, timeout_seconds=config.command_timeout_seconds)
            root = cli.inspect_folder(config.tenant_domain, config.targets.test_folder_token)
            if root.get("type") != "folder" or root.get("title") != args.expected_root_title:
                raise RuntimeError(
                    f"测试根目录不匹配：预期 {args.expected_root_title!r}，实际 {root.get('title')!r}"
                )
            if not config.targets.test_department_folders:
                raise RuntimeError("未配置 targets.test_department_folders")
            writer = DepartmentTestWriter(cli, config.tenant_domain, config.timezone)
            department_runs: list[dict[str, object]] = []
            notifications: list[dict[str, object]] = []
            for department, folder_token in config.targets.test_department_folders.items():
                manifest, results = writer.write(
                    args.report,
                    department,
                    folder_token,
                    department,
                    args.manifest_dir,
                    max_items=None,
                    repair_existing=args.repair_existing,
                )
                department_runs.append(
                    {
                        "department": department,
                        "folder_token": folder_token,
                        "manifest": str(manifest),
                        "items": len(results),
                        "created": sum(row.get("status") == "created" for row in results),
                        "updated": sum(row.get("status") == "updated" for row in results),
                        "repaired": sum(row.get("status") == "repaired" for row in results),
                        "verified": sum(row.get("status") == "existing_verified" for row in results),
                        "unchanged": sum(
                            row.get("status") == "unchanged_verified" for row in results
                        ),
                        "renamed_content_stale": sum(
                            row.get("status") == "renamed_content_stale" for row in results
                        ),
                        "failed": sum(row.get("status") == "failed" for row in results),
                    }
                )
                if args.notify_user_id:
                    notifications.extend(
                        _notify_updated_results(args.notify_user_id, department, results)
                    )
        except Exception as exc:
            logging.getLogger(__name__).exception("Test root sync failed")
            print(json.dumps({"ok": False, "error": str(exc)}, ensure_ascii=False), file=sys.stderr)
            return 1
        print(
            json.dumps(
                {
                    "ok": True,
                    "root_folder_token": config.targets.test_folder_token,
                    "root_folder_title": args.expected_root_title,
                    "departments": department_runs,
                    "notifications_sent": len(notifications),
                    "total_elapsed_seconds": round(time.perf_counter() - command_started, 3),
                },
                ensure_ascii=False,
            )
        )
        return 0
    if args.command == "prune-test-root":
        if not args.dry_run and not args.confirm_prune:
            print(
                json.dumps(
                    {"ok": False, "error": "实际清理必须显式提供 --confirm-prune"},
                    ensure_ascii=False,
                ),
                file=sys.stderr,
            )
            return 1
        command_started = time.perf_counter()
        try:
            config = load_config(args.config)
            cli = TestWriteLarkCLI(
                identity=config.identity,
                timeout_seconds=config.command_timeout_seconds,
            )
            root = cli.inspect_folder(config.tenant_domain, config.targets.test_folder_token)
            if root.get("type") != "folder" or root.get("title") != args.expected_root_title:
                raise RuntimeError(
                    f"测试根目录不匹配：预期 {args.expected_root_title!r}，实际 {root.get('title')!r}"
                )
            if not config.targets.test_department_folders:
                raise RuntimeError("未配置 targets.test_department_folders")

            stamp = datetime.now(ZoneInfo(config.timezone)).strftime("%Y%m%dT%H%M%S")
            args.manifest_dir.mkdir(parents=True, exist_ok=True)
            manifest_path = args.manifest_dir / f"{stamp}-prune-plan.json"
            departments: list[dict[str, object]] = []
            for department, folder_token in config.targets.test_department_folders.items():
                folder = cli.inspect_folder(config.tenant_domain, folder_token)
                if folder.get("type") != "folder" or folder.get("title") != department:
                    raise RuntimeError(
                        f"部门测试目录不匹配：预期 {department!r}，实际 {folder.get('title')!r}"
                    )
                files = cli.list_folder(folder_token)
                groups, conflicts = _plan_version_prune(files)
                planned_remove = sum(len(group["remove"]) for group in groups)
                removed: list[dict[str, object]] = []
                failures: list[dict[str, object]] = []
                remaining_remove = 0
                if not args.dry_run:
                    for group in groups:
                        for old in group["remove"]:
                            try:
                                cli.delete_file(str(old["token"]), str(old["type"]))
                            except Exception as exc:  # noqa: BLE001 - report per file
                                failures.append(
                                    {
                                        "style_no": group["style_no"],
                                        "name": old["name"],
                                        "token": old["token"],
                                        "error": str(exc),
                                    }
                                )
                                continue
                            removed.append(
                                {
                                    "style_no": group["style_no"],
                                    "name": old["name"],
                                    "token": old["token"],
                                }
                            )
                    remaining_groups, remaining_conflicts = _plan_version_prune(
                        cli.list_folder(folder_token)
                    )
                    remaining_remove = sum(len(group["remove"]) for group in remaining_groups)
                    conflicts = remaining_conflicts
                departments.append(
                    {
                        "department": department,
                        "folder_token": folder_token,
                        "files": len(files),
                        "styles_with_old_versions": len(
                            {group["style_no"] for group in groups}
                        ),
                        "planned_remove": planned_remove,
                        "removed": removed,
                        "failures": failures,
                        "remaining_duplicates": remaining_remove,
                        "groups": groups,
                        "conflicts": conflicts,
                    }
                )
            manifest_path.write_text(
                json.dumps(
                    {
                        "generated_at": stamp,
                        "dry_run": args.dry_run,
                        "root_folder_token": config.targets.test_folder_token,
                        "departments": departments,
                    },
                    ensure_ascii=False,
                    indent=2,
                ),
                encoding="utf-8",
            )
        except Exception as exc:
            logging.getLogger(__name__).exception("Test root prune failed")
            print(json.dumps({"ok": False, "error": str(exc)}, ensure_ascii=False), file=sys.stderr)
            return 1

        total_planned = sum(int(row["planned_remove"]) for row in departments)
        total_removed = sum(len(row["removed"]) for row in departments)  # type: ignore[arg-type]
        total_failed = sum(len(row["failures"]) for row in departments)  # type: ignore[arg-type]
        total_remaining = sum(int(row["remaining_duplicates"]) for row in departments)
        payload = {
            "ok": total_failed == 0 and total_remaining == 0,
            "dry_run": args.dry_run,
            "manifest": str(manifest_path),
            "departments": [
                {
                    "department": row["department"],
                    "files": row["files"],
                    "styles_with_old_versions": row["styles_with_old_versions"],
                    "planned_remove": row["planned_remove"],
                    "removed": len(row["removed"]),  # type: ignore[arg-type]
                    "failed": len(row["failures"]),  # type: ignore[arg-type]
                    "remaining_duplicates": row["remaining_duplicates"],
                    "conflicts": len(row["conflicts"]),  # type: ignore[arg-type]
                }
                for row in departments
            ],
            "total_planned_remove": total_planned,
            "total_removed": total_removed,
            "total_failed": total_failed,
            "total_remaining_duplicates": total_remaining,
            "total_elapsed_seconds": round(time.perf_counter() - command_started, 3),
        }
        print(json.dumps(payload, ensure_ascii=False))
        return 0 if payload["ok"] else 1
    if args.command == "notify-pending":
        try:
            config = load_config(args.config)
            not_before = datetime.fromisoformat(args.not_before)
            if not_before.tzinfo is None:
                not_before = not_before.replace(tzinfo=ZoneInfo(config.timezone))
            reader = FeishuReader(
                config,
                ReadOnlyLarkCLI(
                    identity=config.identity,
                    timeout_seconds=config.command_timeout_seconds,
                    retries=config.command_retries,
                ),
            )
            responsible_mapping = reader.responsible_mapping()
            operator_mapping = reader.operator_mapping()
            collection = collect_manifest_notifications(
                args.manifest_dir,
                responsible_mapping=responsible_mapping,
                operator_mapping=operator_mapping,
                not_before=not_before,
                timezone=config.timezone,
                root_title=args.root_title,
            )
            database = DatabaseSettings.from_environment()
            database.validate_postgres()
            sent: list[dict[str, object]] = []
            skipped: list[dict[str, object]] = []
            failed: list[dict[str, object]] = []
            with SSHTunnel(database.ssh):
                with closing(PostgreSQLSnapshotStore(database)) as store:
                    health = store.health()
                    if not health["initialized"]:
                        raise RuntimeError(f"数据库 schema {database.schema} 尚未初始化，请先执行 db-init")
                    queued = sum(
                        store.enqueue_notification(
                            idempotency_key=candidate.idempotency_key,
                            user_id=candidate.user_id,
                            user_name=candidate.user_name,
                            department=candidate.department,
                            style_no=candidate.style_no,
                            target_token=candidate.target_token,
                            target_name=candidate.target_name,
                            target_url=candidate.target_url,
                            target_path=candidate.target_path,
                            source_manifest=candidate.source_manifest,
                            created_at=candidate.created_at,
                        )
                        for candidate in collection.candidates
                    )
                    pending = store.pending_notifications(limit=args.limit)
                    notifier = FeishuNotifier()
                    for row in pending:
                        attempted_at = datetime.now(ZoneInfo(config.timezone)).isoformat()
                        try:
                            notifier.send_to_user(
                                str(row["user_id"]),
                                _format_deferred_notification(row),
                                markdown=True,
                                idempotency_key=str(row["idempotency_key"]),
                            )
                        except Exception as exc:
                            error_message = str(exc)
                            notification_result = {
                                "notification_id": row["notification_id"],
                                "user_name": row["user_name"],
                                "style_no": row["style_no"],
                                "error": error_message,
                            }
                            if is_unavailable_recipient_error(exc):
                                store.mark_notification_skipped(
                                    int(row["notification_id"]),
                                    attempted_at,
                                    "飞书账号不在应用可用范围，按离职或账号不可用跳过",
                                )
                                skipped.append(notification_result)
                            else:
                                store.mark_notification_failed(
                                    int(row["notification_id"]),
                                    attempted_at,
                                    error_message,
                                )
                                failed.append(notification_result)
                        else:
                            store.mark_notification_sent(int(row["notification_id"]), attempted_at)
                            sent.append(
                                {
                                    "notification_id": row["notification_id"],
                                    "user_name": row["user_name"],
                                    "style_no": row["style_no"],
                                }
                            )
        except Exception as exc:
            logging.getLogger(__name__).exception("Deferred notification run failed")
            print(json.dumps({"ok": False, "error": str(exc)}, ensure_ascii=False), file=sys.stderr)
            return 1
        payload = {
            "ok": not failed and not collection.missing_responsible,
            "candidates": len(collection.candidates),
            "queued": queued,
            "pending_processed": len(pending),
            "sent": len(sent),
            "skipped": skipped,
            "failed": failed,
            "missing_responsible": collection.missing_responsible,
        }
        print(json.dumps(payload, ensure_ascii=False))
        return 0 if payload["ok"] else 1
    if args.command in {"db-check", "db-init"}:
        try:
            database = DatabaseSettings.from_environment()
            database.validate_postgres()
            with SSHTunnel(database.ssh):
                with closing(
                    PostgreSQLSnapshotStore(database, initialize=args.command == "db-init")
                ) as store:
                    health = store.health()
        except Exception as exc:
            logging.getLogger(__name__).exception("Database command failed")
            print(json.dumps({"ok": False, "error": str(exc)}, ensure_ascii=False), file=sys.stderr)
            return 1
        print(
            json.dumps(
                {
                    "ok": True,
                    "command": args.command,
                    "database": health["database_name"],
                    "user": health["database_user"],
                    "server_version": health["server_version"],
                    "schema": health["schema"],
                    "initialized": health["initialized"],
                },
                ensure_ascii=False,
            )
        )
        return 0
    try:
        config = load_config(args.config)
        database = DatabaseSettings.from_environment()
        if database.backend == "postgres":
            database.validate_postgres()
            with SSHTunnel(database.ssh):
                store = PostgreSQLSnapshotStore(database)
                service = PreviewService(
                    config,
                    args.state_db,
                    args.report_dir,
                    store=store,
                )
                try:
                    health = store.health()
                    if not health["initialized"]:
                        raise RuntimeError(
                            f"数据库 schema {database.schema} 尚未初始化，请先执行 db-init"
                        )
                    run, json_path, markdown_path = service.scan(
                        source_tokens=set(args.source_token) or None,
                        max_items=args.max_items,
                    )
                finally:
                    service.close()
        else:
            service = PreviewService(config, args.state_db, args.report_dir)
            try:
                run, json_path, markdown_path = service.scan(
                    source_tokens=set(args.source_token) or None,
                    max_items=args.max_items,
                )
            finally:
                service.close()
    except Exception as exc:
        logging.getLogger(__name__).exception("Preview scan failed")
        print(json.dumps({"ok": False, "error": str(exc)}, ensure_ascii=False), file=sys.stderr)
        return 1
    print(
        json.dumps(
            {
                "ok": True,
                "state_backend": database.backend,
                "run_id": run.run_id,
                "items": len(run.items),
                "json_report": str(json_path),
                "markdown_report": str(markdown_path),
            },
            ensure_ascii=False,
        )
    )
    return 0


def _format_test_notification(results: list[dict[str, object]]) -> str:
    """Build one concise, clickable notification for one changed file."""
    row = results[0]
    style = row.get("style_no") or row.get("target_name") or "未知款号"
    name = row.get("target_name") or "未命名"
    url = row.get("target_url") or ""
    lines = [
        "尺码表已更新",
        "",
        f"款号：{style}",
        f"文件：{name}",
        f"[打开尺码表]({url})",
    ]
    return "\n".join(lines)


def _format_deferred_notification(row: dict[str, object]) -> str:
    lines = [
        "尺码表已更新",
        "",
        f"款号：{row.get('style_no') or '未知款号'}",
        f"文件：{row.get('target_name') or '未命名'}",
        f"路径：{row.get('target_path') or ''}",
        f"[打开尺码表]({row.get('target_url') or ''})",
    ]
    return "\n".join(lines)


def _notify_updated_results(
    user_id: str,
    department: str,
    results: list[dict[str, object]],
) -> list[dict[str, object]]:
    changed = [row for row in results if row.get("status") in {"created", "updated"}]
    if not changed:
        logging.getLogger(__name__).info("No created/updated test files; skip notification for %s", department)
        return []
    notifier = FeishuNotifier()
    return [
        notifier.send_to_user(
            user_id,
            _format_test_notification([row]),
            markdown=True,
        )
        for row in changed
    ]

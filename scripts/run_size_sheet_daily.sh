#!/usr/bin/env bash
set -Eeuo pipefail

PROJECT_ROOT="${PROJECT_ROOT:-$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)}"
PYTHON_BIN="${PYTHON_BIN:-$PROJECT_ROOT/.venv/bin/python}"
TASK_MODE="${DAILY_TASK_MODE:-scan-only}"
TEST_SYNC_ENABLED="${DAILY_TEST_SYNC_ENABLED:-false}"
EXPECTED_TEST_ROOT_TITLE="${DAILY_EXPECTED_TEST_ROOT_TITLE:-尺寸表}"
NOTIFY_USER_ID="${DAILY_NOTIFY_USER_ID:-}"

resolve_project_path() {
    local value="$1"
    if [[ "$value" = /* ]]; then
        printf '%s\n' "$value"
    else
        printf '%s\n' "$PROJECT_ROOT/$value"
    fi
}

LOG_DIR="$(resolve_project_path "${DAILY_LOG_DIR:-var/log}")"
LOCK_FILE="$(resolve_project_path "${DAILY_LOCK_FILE:-var/run/size-sheet-daily.lock}")"
RUN_DIR="$PROJECT_ROOT/var/run"

umask 077
mkdir -p "$LOG_DIR" "$(dirname "$LOCK_FILE")" "$RUN_DIR"

if [[ ! -x "$PYTHON_BIN" ]]; then
    echo "每日任务启动失败：找不到 Python 可执行文件 $PYTHON_BIN" >&2
    exit 1
fi
if ! command -v lark-cli >/dev/null 2>&1; then
    echo "每日任务启动失败：PATH 中找不到 lark-cli" >&2
    exit 1
fi
if ! command -v flock >/dev/null 2>&1; then
    echo "每日任务启动失败：服务器缺少 flock，请安装 util-linux" >&2
    exit 1
fi

exec 9>"$LOCK_FILE"
if ! flock -n 9; then
    echo "尺寸表每日任务已有实例在运行，本次安全跳过。"
    exit 0
fi

STAMP="$(date '+%Y%m%dT%H%M%S')"
LOG_FILE="$LOG_DIR/size-sheet-daily-$STAMP.log"
SCAN_OUTPUT="$RUN_DIR/scan-$STAMP.json"

cleanup() {
    rm -f "$SCAN_OUTPUT"
}
trap cleanup EXIT

exec > >(tee -a "$LOG_FILE") 2>&1

cd "$PROJECT_ROOT"
export PYTHONPATH="$PROJECT_ROOT/src${PYTHONPATH:+:$PYTHONPATH}"
export LARKSUITE_CLI_NO_UPDATE_NOTIFIER=1
export LARKSUITE_CLI_NO_SKILLS_NOTIFIER=1

echo "[$(date --iso-8601=seconds)] 尺寸表每日任务开始，模式：$TASK_MODE"

if ! "$PYTHON_BIN" -m size_sheet_preview scan >"$SCAN_OUTPUT"; then
    echo "[$(date --iso-8601=seconds)] 全量扫描失败。"
    exit 1
fi
cat "$SCAN_OUTPUT"

REPORT_PATH="$(
    "$PYTHON_BIN" -c \
        'import json, pathlib, sys; payload=json.loads(pathlib.Path(sys.argv[1]).read_text(encoding="utf-8").splitlines()[-1]); print(payload["json_report"])' \
        "$SCAN_OUTPUT"
)"
if [[ "$REPORT_PATH" != /* ]]; then
    REPORT_PATH="$PROJECT_ROOT/$REPORT_PATH"
fi
if [[ ! -f "$REPORT_PATH" ]]; then
    echo "扫描成功但找不到 JSON 报告：$REPORT_PATH" >&2
    exit 1
fi

case "$TASK_MODE" in
    scan-only)
        echo "[$(date --iso-8601=seconds)] 扫描完成；按配置不写入飞书测试目录。"
        ;;
    sync-test-root)
        if [[ "$TEST_SYNC_ENABLED" != "true" ]]; then
            echo "已选择 sync-test-root，但 DAILY_TEST_SYNC_ENABLED 不是 true，拒绝写入。" >&2
            exit 1
        fi
        "$PYTHON_BIN" -m size_sheet_preview sync-test-root \
            --report "$REPORT_PATH" \
            --expected-root-title "$EXPECTED_TEST_ROOT_TITLE" \
            --notify-user-id "$NOTIFY_USER_ID" \
            --confirm-test-write
        echo "[$(date --iso-8601=seconds)] 测试目录同步和回读验证完成。"
        ;;
    *)
        echo "不支持的 DAILY_TASK_MODE：$TASK_MODE" >&2
        exit 1
        ;;
esac

echo "[$(date --iso-8601=seconds)] 尺寸表每日任务成功结束。日志：$LOG_FILE"

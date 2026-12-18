#!/usr/bin/env bash
set -Eeuo pipefail

PROJECT_ROOT="${PROJECT_ROOT:-$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)}"
PYTHON_BIN="${PYTHON_BIN:-$PROJECT_ROOT/.venv/bin/python}"
MANIFEST_DIR="${DAILY_NOTIFY_MANIFEST_DIR:-reports/test-root-sync}"
NOT_BEFORE="${DAILY_NOTIFY_NOT_BEFORE:-}"
ROOT_TITLE="${DAILY_EXPECTED_TEST_ROOT_TITLE:-尺寸表}"
LOG_DIR="$PROJECT_ROOT/${DAILY_LOG_DIR:-var/log}"
LOCK_FILE="$PROJECT_ROOT/var/run/size-sheet-notify.lock"

umask 077
mkdir -p "$LOG_DIR" "$(dirname "$LOCK_FILE")"

if [[ -z "$NOT_BEFORE" ]]; then
    echo "延迟通知启动失败：DAILY_NOTIFY_NOT_BEFORE 不能为空。" >&2
    exit 1
fi
if [[ ! -x "$PYTHON_BIN" ]]; then
    echo "延迟通知启动失败：找不到 Python 可执行文件 $PYTHON_BIN" >&2
    exit 1
fi
if ! command -v lark-cli >/dev/null 2>&1; then
    echo "延迟通知启动失败：PATH 中找不到 lark-cli" >&2
    exit 1
fi
if ! command -v flock >/dev/null 2>&1; then
    echo "延迟通知启动失败：服务器缺少 flock。" >&2
    exit 1
fi

exec 9>"$LOCK_FILE"
if ! flock -n 9; then
    echo "尺寸表延迟通知已有实例在运行，本次安全跳过。"
    exit 0
fi

STAMP="$(date '+%Y%m%dT%H%M%S')"
LOG_FILE="$LOG_DIR/size-sheet-notify-$STAMP.log"
exec > >(tee -a "$LOG_FILE") 2>&1

cd "$PROJECT_ROOT"
export PYTHONPATH="$PROJECT_ROOT/src${PYTHONPATH:+:$PYTHONPATH}"
export LARKSUITE_CLI_NO_UPDATE_NOTIFIER=1
export LARKSUITE_CLI_NO_SKILLS_NOTIFIER=1

echo "[$(date --iso-8601=seconds)] 开始向实际部门负责人发送尺寸表通知。"
"$PYTHON_BIN" -m size_sheet_preview notify-pending \
    --manifest-dir "$MANIFEST_DIR" \
    --not-before "$NOT_BEFORE" \
    --root-title "$ROOT_TITLE"
echo "[$(date --iso-8601=seconds)] 尺寸表延迟通知任务结束。日志：$LOG_FILE"

#!/bin/bash
# 上传更新到服务器

set -e

# 服务器配置
SERVER_USER="root"
SERVER_HOST="203.0.113.20"
SERVER_PATH="/opt/size-sheet-automation"
SSH_KEY="/home/user/.ssh/id_ed25519"

echo "=== 上传代码更新到服务器 ==="

# 上传 src 目录
echo "上传 src/ 目录..."
rsync -avz --delete \
    -e "ssh -i $SSH_KEY" \
    src/ \
    ${SERVER_USER}@${SERVER_HOST}:${SERVER_PATH}/src/

# 上传 tests 目录
echo "上传 tests/ 目录..."
rsync -avz --delete \
    -e "ssh -i $SSH_KEY" \
    tests/ \
    ${SERVER_USER}@${SERVER_HOST}:${SERVER_PATH}/tests/

echo ""
echo "=== 上传完成 ==="
echo ""
echo "接下来需要手动执行以下操作："
echo "1. SSH 登录服务器: ssh -i $SSH_KEY ${SERVER_USER}@${SERVER_HOST}"
echo "2. 切换到项目目录: cd ${SERVER_PATH}"
echo "3. 运行测试验证: PYTHONPATH=src .venv/bin/python -m unittest tests.test_xlsx_reader.XlsxReaderTests -v"
echo "4. 如需重启服务: sudo systemctl restart size-sheet-daily.service"

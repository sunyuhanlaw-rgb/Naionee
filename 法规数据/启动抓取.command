#!/bin/bash
# 双击启动网页抓取脚本
# 双击本文件即可运行，无需手动打开终端

cd "$(dirname "$0")"

echo "=============================================="
echo "  网页抓取工具 启动中..."
echo "=============================================="
echo

# 优先使用带 docx/pdf 转换依赖的虚拟环境
PY=/Users/JennySun/.workbuddy/binaries/python/envs/default/bin/python3
[ -x "$PY" ] || PY=/Users/JennySun/.workbuddy/binaries/python/versions/3.13.12/bin/python3
"$PY" web_scraper.py

echo
read -n 1 -s -r -p "运行结束，按任意键关闭窗口..."

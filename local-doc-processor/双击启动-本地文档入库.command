#!/bin/bash
# ============================================================
#  本地文档 -> Markdown（清洗 + 脱敏 + 三层检测 + 元数据双写）
#  双击本文件即可运行；输入配置：同目录 本地.txt（任务行格式）
# ============================================================
cd "$(dirname "$0")"

echo "=============================================="
echo "   本地文档入库工具  启动中..."
echo "=============================================="
echo

PY=""
for c in "$HOME/.workbuddy/binaries/python/envs/default/bin/python3" \
         "$HOME/.workbuddy/binaries/python/versions/3.13.12/bin/python3" \
         /usr/bin/python3; do
  [ -x "$c" ] && PY="$c" && break
done
[ -n "$PY" ] || PY=$(command -v python3)
[ -n "$PY" ] || { echo "未找到 python3，请先安装 Python 3.9+"; read -n 1 -s -r -p "按任意键退出..."; exit 1; }

"$PY" 本地文档入库.py

echo
read -n 1 -s -r -p "运行结束，按任意键关闭窗口..."
echo

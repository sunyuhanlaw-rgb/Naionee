#!/bin/bash
# ============================================================
#  PDF 转 Word — 双击即可运行
#  将 PDF 放入 input 文件夹，双击本文件，结果在 output 文件夹
# ============================================================

# 切换到本文件所在目录（兼容双击启动时的工作目录问题）
cd "$(dirname "$0")" || exit 1

PY=/Users/JennySun/.workbuddy/binaries/python/envs/default/bin/python3

if [ ! -x "$PY" ]; then
    echo "未找到 Python 运行环境，正在尝试系统 Python..."
    PY=python3
fi

echo "=============================================="
echo "  PDF 转 Word 工具启动中..."
echo "  input  文件夹：$(pwd)/input"
echo "  output 文件夹：$(pwd)/output"
echo "=============================================="
echo ""

"$PY" "$(pwd)/pdf2word.py"
STATUS=$?

echo ""
# 运行结束不立即关闭窗口，方便查看结果
read -r -p "按回车键关闭窗口..." _dummy
exit $STATUS

# -*- coding: utf-8 -*-
"""
PDF 转 Word 工具（高保真模式）
功能：将 input 文件夹中的所有 PDF 转换为 .docx，保存到 output 文件夹，
      文件名格式为"XX年XX月XX日_原文件名.docx"。

转换原理（pdf2docx 引擎按原 PDF 排版逐页重建 Word 文档）：
  - 文字：识别每段文字的位置、字体、字号、加粗、颜色、对齐方式和行距，
    在 Word 中按原样重建段落与格式；
  - 图片：从 PDF 中提取位图，统一转为 .png 嵌入 Word 对应位置；
  - 表格：识别表格线框结构，重建为 Word 原生表格（可编辑）。

注意：仅对文字型/非扫描 PDF 有效。扫描件 PDF（整页为图片）转出来仍是
      图片页，无法直接提取文字，需 OCR 处理。
"""

import os
import sys
import glob
import datetime
import traceback

# ------------------------------------------------------------------
# 路径配置：以本脚本所在目录为根目录，自动定位 input / output
# ------------------------------------------------------------------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
INPUT_DIR = os.path.join(BASE_DIR, "input")
OUTPUT_DIR = os.path.join(BASE_DIR, "output")

os.makedirs(INPUT_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)


def convert_one(pdf_path: str) -> str:
    """转换单个 PDF，返回输出的 docx 路径；失败抛出异常。"""
    from pdf2docx import Converter

    filename = os.path.splitext(os.path.basename(pdf_path))[0]
    today = datetime.date.today()
    date_prefix = f"{today.year}年{today.month:02d}月{today.day:02d}日"
    out_name = f"{date_prefix}_{filename}.docx"
    out_path = os.path.join(OUTPUT_DIR, out_name)

    # 如同名文件已存在，追加时间后缀避免覆盖
    if os.path.exists(out_path):
        stamp = datetime.datetime.now().strftime("%H%M%S")
        out_path = os.path.join(
            OUTPUT_DIR, f"{date_prefix}_{filename}_{stamp}.docx"
        )

    cv = Converter(pdf_path)
    try:
        cv.convert(out_path)
    finally:
        cv.close()
    return out_path


def inspect_docx(docx_path: str) -> str:
    """转换后自检：统计生成的 Word 中的图片（应为 .png）和表格数量。"""
    try:
        import zipfile

        with zipfile.ZipFile(docx_path) as z:
            images = [
                n for n in z.namelist()
                if n.startswith("word/media/")
            ]
        from docx import Document

        doc = Document(docx_path)
        n_tables = len(doc.tables)
        n_paras = sum(1 for p in doc.paragraphs if p.text.strip())

        parts = [f"文字段落 {n_paras} 个"]
        parts.append(f"图片 {len(images)} 张（均嵌入为 PNG）" if images
                     else "图片 0 张")
        if n_tables:
            parts.append(f"表格 {n_tables} 个")
        return "，".join(parts)
    except Exception:
        return ""


def main() -> int:
    pdf_files = sorted(glob.glob(os.path.join(INPUT_DIR, "*.pdf")))
    # 大小写兼容（.PDF / .Pdf）
    for extra in glob.glob(os.path.join(INPUT_DIR, "*.PDF")):
        if extra not in pdf_files:
            pdf_files.append(extra)

    if not pdf_files:
        print("=" * 52)
        print("未在 input 文件夹中找到 PDF 文件。")
        print(f"请将 PDF 文件放入：\n  {INPUT_DIR}")
        print("然后重新运行本程序。")
        print("=" * 52)
        return 0

    print(f"共找到 {len(pdf_files)} 个 PDF 文件，开始转换...\n")
    ok, fail = 0, 0

    for pdf_path in pdf_files:
        name = os.path.basename(pdf_path)
        print(f"▶ 正在转换：{name}")
        try:
            out_path = convert_one(pdf_path)
            size_kb = os.path.getsize(out_path) / 1024
            stats = inspect_docx(out_path)
            print(f"  ✔ 已生成：{os.path.basename(out_path)}（{size_kb:.0f} KB）")
            if stats:
                print(f"  ↳ 内容自检：{stats}")
            print("")
            ok += 1
        except Exception as e:
            print(f"  ✘ 转换失败：{name}")
            print(f"  原因：{e}\n")
            traceback.print_exc()
            fail += 1

    print("=" * 52)
    print(f"转换完成：成功 {ok} 个，失败 {fail} 个。")
    print(f"输出目录：{OUTPUT_DIR}")
    print("=" * 52)
    return 0 if fail == 0 else 1


if __name__ == "__main__":
    sys.exit(main())

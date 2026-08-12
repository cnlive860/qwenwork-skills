#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
从制度PDF提取全文并过滤电子水印行，输出txt。

用法:
    python3 extract_text.py <input.pdf> <output.txt>

依赖: pypdf (pip install pypdf；本机PyPDF2 1.26的extractText()中文乱码，勿用)

背景:
- 中石化等企业制度PDF带电子水印行(形如 "tianzhy62  田中玉  2026-08-12 11:13:34")，
  正则过滤后正文更干净。
- 若PDF无此水印格式，过滤不影响正文。
"""
import re
import sys

WATERMARK_RE = re.compile(r"^[a-z]+\d+\s+\S+\s+\d{4}-\d{2}-\d{2}")


def extract_pdf_text(pdf_path: str, out_path: str) -> int:
    from pypdf import PdfReader

    reader = PdfReader(pdf_path)
    n_pages = len(reader.pages)
    with open(out_path, "w", encoding="utf-8") as f:
        for i, page in enumerate(reader.pages):
            text = page.extract_text() or ""
            lines = [
                ln for ln in text.split("\n") if not WATERMARK_RE.match(ln)
            ]
            f.write(f"\n===== 第{i+1}页 =====\n" + "\n".join(lines) + "\n")
    return n_pages


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("用法: python3 extract_text.py <input.pdf> <output.txt>")
        sys.exit(1)
    n = extract_pdf_text(sys.argv[1], sys.argv[2])
    print(f"done: {n} pages -> {sys.argv[2]}")

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
从JSON比对数据生成"制度修订差异对照表"Excel（两个Sheet）。

用法:
    python3 make_excel.py compare_data.json <输出目录或xlsx路径>

compare_data.json 结构:
{
  "sheet1_title": "逐条差异对照表",
  "sheet2_title": "章节结构对照",
  "old_ver": "2022年7月版",
  "new_ver": "2026.8.3版",
  "rows": [
    {"old": "1.3.2", "new": "1.3.1.1", "type": "编号调整",
     "old_text": "旧制度原文...", "new_text": "修订稿原文...", "note": "变化要点..."},
    ...
  ],
  "struct": [
    {"old": "第1章 总则", "new": "第1章 总则", "note": "调整说明..."},
    ...
  ],
  "overview": "总体修订方向概述...",
  "notes": "使用说明/注意事项..."
}

变更类型与配色（新增绿/删除红/修改黄/合并紫/其余灰）：
  新增 / 删除 / 修改 / 合并 / 合并修改 / 移章扩展 / 移章修改 / 拆分修改 /
  编号调整 / 保留 / 备注
"""
import json
import sys

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

TYPE_FONTS = {
    "新增": Font(name="微软雅黑", size=10, bold=True, color="007A33"),
    "删除": Font(name="微软雅黑", size=10, bold=True, color="C00000"),
    "修改": Font(name="微软雅黑", size=10, bold=True, color="B45309"),
    "合并": Font(name="微软雅黑", size=10, bold=True, color="7C3AED"),
    "合并修改": Font(name="微软雅黑", size=10, bold=True, color="7C3AED"),
    "移章扩展": Font(name="微软雅黑", size=10, bold=True, color="7C3AED"),
    "移章修改": Font(name="微软雅黑", size=10, bold=True, color="7C3AED"),
    "拆分修改": Font(name="微软雅黑", size=10, bold=True, color="7C3AED"),
    "编号调整": Font(name="微软雅黑", size=10, bold=True, color="4A5568"),
    "保留": Font(name="微软雅黑", size=10, bold=True, color="4A5568"),
    "备注": Font(name="微软雅黑", size=10, bold=True, color="4A5568"),
}
TYPE_FILLS = {
    "新增": PatternFill("solid", fgColor="E2F0D9"),
    "删除": PatternFill("solid", fgColor="FBE4E4"),
    "修改": PatternFill("solid", fgColor="FFF2CC"),
    "合并": PatternFill("solid", fgColor="EDE0F8"),
    "合并修改": PatternFill("solid", fgColor="EDE0F8"),
    "移章扩展": PatternFill("solid", fgColor="EDE0F8"),
    "移章修改": PatternFill("solid", fgColor="EDE0F8"),
    "拆分修改": PatternFill("solid", fgColor="EDE0F8"),
    "编号调整": PatternFill("solid", fgColor="F2F2F2"),
    "保留": PatternFill("solid", fgColor="F2F2F2"),
    "备注": PatternFill("solid", fgColor="F2F2F2"),
}


def build_comparison_excel(data: dict, out_path: str) -> None:
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_font = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="305496")
    body_font = Font(name="微软雅黑", size=10)
    wrap = Alignment(wrap_text=True, vertical="top", horizontal="left")
    center = Alignment(wrap_text=True, vertical="center", horizontal="center")

    wb = Workbook()

    # ---- Sheet1 逐条差异对照表 ----
    ws = wb.active
    ws.title = data.get("sheet1_title", "逐条差异对照表")
    headers = ["序号", "旧条款编号", "新条款编号", "变更类型",
               f"原制度内容（{data.get('old_ver', '旧版')}）",
               f"修订稿内容（{data.get('new_ver', '修订稿')}）", "变化要点"]
    widths = [6, 12, 12, 10, 46, 46, 52]
    for c, (h, w) in enumerate(zip(headers, widths), 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = border
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.row_dimensions[1].height = 28

    r = 2
    for i, row in enumerate(data["rows"], 1):
        vals = [i, row.get("old", ""), row.get("new", ""), row.get("type", ""),
                row.get("old_text", ""), row.get("new_text", ""), row.get("note", "")]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = body_font
            cell.border = border
            cell.alignment = wrap if c >= 5 else center
            if c == 4:
                typ = row.get("type", "")
                cell.font = TYPE_FONTS.get(typ, body_font)
                cell.fill = TYPE_FILLS.get(typ, PatternFill())
        r += 1
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:G{r-1}"

    # ---- Sheet2 章节结构对照 ----
    ws2 = wb.create_sheet(data.get("sheet2_title", "章节结构对照"))
    headers2 = ["旧版章节", "修订稿章节", "结构调整说明"]
    widths2 = [30, 34, 80]
    for c, (h, w) in enumerate(zip(headers2, widths2), 1):
        cell = ws2.cell(row=1, column=c, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = border
        ws2.column_dimensions[get_column_letter(c)].width = w
    ws2.row_dimensions[1].height = 28

    r = 2
    for row in data.get("struct", []):
        for c, v in enumerate([row.get("old", ""), row.get("new", ""), row.get("note", "")], 1):
            cell = ws2.cell(row=r, column=c, value=v)
            cell.font = body_font
            cell.border = border
            cell.alignment = wrap if c == 3 else center
        r += 1
    ws2.freeze_panes = "A2"

    if data.get("overview"):
        r += 1
        cell = ws2.cell(row=r, column=1, value="总体修订方向概述")
        cell.font = Font(name="微软雅黑", size=11, bold=True, color="1F4E79")
        cell.alignment = wrap
        ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        cell2 = ws2.cell(row=r, column=3, value=data["overview"])
        cell2.font = body_font
        cell2.alignment = wrap
        est = max(4, len(data["overview"]) // 90 + 6)
        ws2.row_dimensions[r].height = min(est * 15, 300)

    if data.get("notes"):
        r += 2
        c = ws2.cell(row=r, column=1, value=data["notes"])
        c.font = Font(name="微软雅黑", size=10, color="595959")
        c.alignment = wrap
        ws2.merge_cells(start_row=r, start_column=1, end_row=r + 5, end_column=3)

    wb.save(out_path)


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("用法: python3 make_excel.py compare_data.json <输出xlsx路径>")
        sys.exit(1)
    with open(sys.argv[1], encoding="utf-8") as f:
        payload = json.load(f)
    build_comparison_excel(payload, sys.argv[2])
    print("saved:", sys.argv[2])

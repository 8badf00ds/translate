"""Build a demo workbook that covers every cell type the translator must handle."""
from __future__ import annotations

from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


def build_demo_workbook(path: Path | str) -> Path:
    destination = Path(path)
    workbook = Workbook()

    ws = workbook.active
    ws.title = "主表"

    header_fill = PatternFill("solid", fgColor="FFD9EAF7")
    header_font = Font(name="Arial", size=12, bold=True, color="FF1F4E78")
    header_align = Alignment(horizontal="center", vertical="center")
    thin = Side(style="thin", color="FF4472C4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for column, value in enumerate(["产品名称", "Product Name", "备注说明", "Remarks"], 1):
        cell = ws.cell(row=1, column=column, value=value)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align
        cell.border = border
    ws.row_dimensions[1].height = 24

    ws["A2"] = "中英混杂的 Product 描述"
    ws["B2"] = "Version 2.0"
    ws["C2"] = 12345
    ws["D2"] = date(2026, 12, 14)
    ws["D2"].number_format = "yyyy-mm-dd"

    ws["A3"] = "第一行中文\nSecond line keep\n第三行 混合 English"
    ws["A3"].alignment = Alignment(wrap_text=True, vertical="top")
    ws["B3"] = "=SUM(C2,100)"
    ws["B3"].fill = PatternFill("solid", fgColor="FFF2F2F2")
    ws["B3"].font = Font(bold=True)
    ws["C3"] = "---"
    ws["D3"] = "重复文本"
    ws.row_dimensions[3].height = 45

    accent_fill = PatternFill("solid", fgColor="FFFCE4D6")
    accent_font = Font(name="Arial", size=11, bold=True, color="FFC00000")
    accent_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row in (4, 5):
        for column in (1, 2):
            cell = ws.cell(row=row, column=column)
            cell.fill = accent_fill
            cell.font = accent_font
            cell.alignment = accent_align
            cell.border = border
    ws["A4"] = "合并单元格标题"
    ws.merge_cells("A4:B5")
    ws["C4"] = "重复文本"
    ws["D4"] = "重复文本"

    ws["C5"] = "带背景色的标题"
    ws["C5"].fill = PatternFill("solid", fgColor="FFE2EFDA")
    ws["C5"].font = Font(name="Arial", size=11, bold=True, italic=True, color="FF375623")
    ws["C5"].alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    ws["C5"].border = border
    ws["C5"].number_format = "@"
    ws["D5"] = "纯中文"
    ws.row_dimensions[5].height = 30

    ws["A6"] = "重复文本"
    ws["B6"] = 3.14159
    ws["C6"] = "Sheet 名称保持不变"

    ws["A7"] = "  带缩进的中文标题  "
    ws["B7"] = '=IF(C2>0,"有货","缺货")'
    ws["C7"] = "合计：1,234.50 元"
    ws["D7"] = "OK"

    for column, width in zip("ABCD", (28, 24, 20, 18)):
        ws.column_dimensions[column].width = width

    ws2 = workbook.create_sheet("第二页")
    ws2["A1"] = "重复文本"
    ws2["A2"] = "第二页标题"
    ws2["B2"] = "Notes"
    ws2["A3"] = 42
    ws2["A4"] = "=SUM(主表!C2,100)"
    ws2.column_dimensions["A"].width = 22

    workbook.create_sheet("空表")
    destination.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(destination)
    workbook.close()
    return destination

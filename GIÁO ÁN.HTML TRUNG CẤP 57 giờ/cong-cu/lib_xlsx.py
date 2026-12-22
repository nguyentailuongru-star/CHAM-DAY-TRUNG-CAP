# -*- coding: utf-8 -*-
"""Tạo tệp Excel mẫu cho học viên (mở được trên Excel 2013)."""
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

THIN = Side(style="thin", color="BFBFBF")


def sheet(wb, name, title, header, rows=(), widths=None, lists=None, color="1F4E79", first=False, wrap=True, freeze=True):
    """lists: {"E": ["Có","Không"]} -> danh sách thả xuống cho cột E (dòng dữ liệu)."""
    ws = wb.active if first else wb.create_sheet(name)
    ws.title = name
    r0 = 1
    if title:
        ws.cell(1, 1, title).font = Font(bold=True, size=12)
        r0 = 2
    for j, hd in enumerate(header, 1):
        c = ws.cell(r0, j, hd)
        c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor=color)
        c.alignment = Alignment(wrap_text=True, vertical="center"); c.border = Border(THIN, THIN, THIN, THIN)
    for i, row in enumerate(rows, r0 + 1):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            c.alignment = Alignment(wrap_text=wrap, vertical="top"); c.border = Border(THIN, THIN, THIN, THIN)
    n = max(len(rows), 1)
    for col, vals in (lists or {}).items():
        dv = DataValidation(type="list", formula1='"' + ",".join(vals) + '"', allow_blank=True, showErrorMessage=True,
                            error="Chọn trong danh sách")
        ws.add_data_validation(dv)
        dv.add(f"{col}{r0 + 1}:{col}{r0 + max(n, 20)}")
    for j, w in enumerate(widths or [], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    if freeze:
        ws.freeze_panes = ws.cell(r0 + 1, 1)
    return ws


def new():
    wb = Workbook()
    wb.properties.creator = "Khoa 2 - Học viện PCCC và CNCH"
    return wb

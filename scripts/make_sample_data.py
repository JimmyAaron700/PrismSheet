# -*- coding: utf-8 -*-
"""生成 PrismSheet 演示/测试用的 Excel 样本。

用法::

    .venv\\Scripts\\python.exe scripts\\make_sample_data.py [输出目录]

生成内容：
* ``台账_A.xlsx`` / ``台账_B.xlsx``：带大标题（合并单元格）+ 表头在第 2 行 + 样式
* ``销售明细.xlsx``：含"区域"列（含空值）、非法字符列值，用于拆分与重命名测试
"""

from __future__ import annotations

import os
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


def _style_header(ws, row: int, last_col: int) -> None:
    thin = Side(style="thin", color="111111")
    for col in range(1, last_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="C8102E")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)


def _style_title(ws, last_col: int, text: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    cell = ws.cell(row=1, column=1, value=text)
    cell.font = Font(name="微软雅黑", size=14, bold=True)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28


def make_ledger(path: str, title: str, rows) -> None:
    """带大标题的台账：表头在第 2 行。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "台账"

    headers = ["工程编号", "工程名称", "工程类别", "审定价(元)", "审定日期"]
    _style_title(ws, len(headers), title)

    for col, name in enumerate(headers, start=1):
        ws.cell(row=2, column=col, value=name)
    _style_header(ws, 2, len(headers))
    ws.row_dimensions[2].height = 22

    for offset, record in enumerate(rows, start=3):
        for col, value in enumerate(record, start=1):
            cell = ws.cell(row=offset, column=col, value=value)
            if col == 4:
                cell.number_format = "#,##0.00"
            if col == 5:
                cell.number_format = "yyyy-mm-dd"

    widths = [16, 30, 14, 14, 14]
    for col, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col)].width = width

    ws.freeze_panes = "A3"
    wb.save(path)
    wb.close()


def make_sales(path: str) -> None:
    """用于拆分测试：含空值、非法字符、重复值。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "销售明细"

    headers = ["单号", "区域", "客户", "金额", "备注"]
    _style_title(ws, len(headers), "2026 年销售明细（演示）")
    for col, name in enumerate(headers, start=1):
        ws.cell(row=2, column=col, value=name)
    _style_header(ws, 2, len(headers))

    data = [
        ["S-001", "浦东新区", "甲公司", 12000.5, "首批"],
        ["S-002", "徐汇区", "乙公司", 8800, ""],
        ["S-003", None, "丙公司", 4300.75, "区域待补"],
        ["S-004", "浦东新区", "丁公司", 15600, "复购"],
        ["S-005", "静安/黄浦", "戊公司", 9900, "含非法字符"],
        ["S-006", "", "己公司", 2100, "空字符串"],
        ["S-007", "徐汇区", "庚公司", 30500, "大单"],
    ]
    for offset, record in enumerate(data, start=3):
        for col, value in enumerate(record, start=1):
            cell = ws.cell(row=offset, column=col, value=value)
            if col == 4:
                cell.number_format = "#,##0.00"

    for col, width in enumerate([12, 16, 16, 14, 16], start=1):
        ws.column_dimensions[get_column_letter(col)].width = width

    ws.freeze_panes = "A3"
    wb.save(path)
    wb.close()


def main() -> int:
    target = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.getcwd(), "sample_data")
    os.makedirs(target, exist_ok=True)

    make_ledger(
        os.path.join(target, "台账_A.xlsx"),
        "2026 年第一批结算台账（演示）",
        [
            ["GC-2026-001", "浦东新区中压管线改造", "管网", 1250000.00, "2026-03-15"],
            ["GC-2026-002", "徐汇区低压支管更新", "管网", 860000.50, "2026-04-02"],
        ],
    )
    make_ledger(
        os.path.join(target, "台账_B.xlsx"),
        "2026 年第二批结算台账（演示）",
        [
            ["GC-2026-003", "静安区庭院管网整治", "庭院", 640000.00, "2026-05-20"],
            ["GC-2026-004", "黄浦区老旧表具更换", "表具", 320000.80, "2026-06-11"],
            ["GC-2026-005", "长宁区调压站改造", "场站", 980000.00, "2026-07-08"],
        ],
    )
    make_sales(os.path.join(target, "销售明细.xlsx"))

    print(f"样本已生成到：{target}")
    for name in sorted(os.listdir(target)):
        print(f"  - {name}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

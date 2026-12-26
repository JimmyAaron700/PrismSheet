"""数据整理规则与回读测试。仅生成临时样表。"""
import sys
import unittest
from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from core.clean_rules import Rule, Settings, clean_text, convert, parse_date, parse_number
from core.cleaner import clean_files, scan_files
from core.common import PrismSheetError, Reporter, TaskCancelled


class CleanTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.path = self.root / "数据.xlsx"

    def make(self, *rows, path=None):
        book = Workbook()
        for row in rows:
            book.active.append(row)
        book.save(path or self.path)
        return book

    def run_one(self, settings=Settings(), rules=None, header=1):
        plans = scan_files([self.path], header=header)
        result = clean_files(plans, settings, rules)
        book = load_workbook(result.paths[0])
        self.addCleanup(book.close)
        return result, book.active

    def test_whitespace(self):
        self.assertEqual(clean_text(" \u200b甲 乙\t\u3000", Rule()), "甲 乙")
        self.assertEqual(clean_text("a \u00a0\u3000b", Rule("fold")), "a b")
        self.assertEqual(clean_text("a \u00a0\u3000b", Rule("all")), "ab")
        self.assertEqual(clean_text("\t　A  \n", Rule("keep", "keep", False)), "\t　A  \n")

    def test_line_breaks(self):
        for sep in ("\r\n", "\n", "\r"):
            self.assertEqual(clean_text(f"a{sep}b", Rule(line="space")), "a b")
            self.assertEqual(clean_text(f"a{sep}b", Rule(line="remove")), "ab")
            self.assertEqual(clean_text(f"a{sep}b", Rule()), f"a{sep}b")

    def test_number(self):
        for raw, expected in [("0", 0), ("￥1,200.50", 1200.5), ("（1,222.30）", -1222.3),
                              (" -0.1 ", -.1), ("+12", 12), ("123456789012345", 123456789012345)]:
            self.assertEqual(parse_number(raw), expected)
        for bad in ("00023", "1234567890123456", "1,22.2", "12,345,67", "1e6", "+", "N/A",
                    "1.234567890123456", "(-1)", "∞", "1.2.3", "1亿"):
            self.assertIsNone(parse_number(bad))

    def test_dates(self):
        for raw in ("2024/2/9", "2024-2-09", "20240209", "2024.02.09", "2024年2月9日"):
            self.assertEqual(parse_date(raw), datetime(2024, 2, 9))
        for raw in ("2025/02/29", "01/02/2025", "2025-12/24", "2026年13月2日", "2025-1-1 24:00"):
            self.assertIsNone(parse_date(raw))
        value, fmt, failed = convert("2024-2-29 9:08:07", Rule(), "date", Settings())
        self.assertEqual((value, fmt, failed), (datetime(2024, 2, 29, 9, 8, 7), "yyyy-mm-dd hh:mm:ss", False))

    def test_auto_and_safety(self):
        self.make(["编号", "日期", "预算价", "电话", "名称"], ["001", "2024/2/29", "1,234.56", "13800000000", " 甲 "],
                  ["002", 20260101, "0.00", "12345678901", "乙"])
        result, ws = self.run_one(header=0)
        self.assertEqual((result.numbers, result.dates), (2, 2))
        self.assertEqual(list(ws.values)[1], ("001", datetime(2024, 2, 29), 1234.56, "13800000000", "甲"))
        self.assertEqual(ws["C2"].number_format, "#,##0.00")
        self.assertEqual(ws["B3"].value, datetime(2026, 1, 1))

    def test_invalid_unchanged(self):
        self.make(["日期", "金额"], ["2026-2-28", "1234.00"], [" 2026/2/29 ", "123,4"], [None, "001"])
        result, ws = self.run_one()
        self.assertEqual(result.invalid, 3)
        self.assertEqual(list(ws.values)[2:], [(" 2026/2/29 ", "123,4"), (None, "001")])

    def test_delete_rows_columns(self):
        self.make(["项目", None, "数量"], [" \t", None, "\u3000"], ["", None, 0],
                  [None, None, False], [None, None, None], ["尾", None, "2"])
        result, ws = self.run_one(Settings(columns=True))
        self.assertEqual((result.rows, result.cols), (2, 1))
        self.assertEqual(list(ws.values), [("项目", "数量"), (None, 0), (None, False), ("尾", 2)])
        self.assertIs(ws["B3"].value, False)

    def test_merge_and_dimensions(self):
        book = self.make(["标题"], [], ["列名", None, "列名"], [], ["合并", None, "下"], [], ["尾"])
        ws = book.active
        ws.merge_cells("A5:A6")
        ws.row_dimensions[5].height = 34
        ws.column_dimensions["C"].width = 44
        book.save(self.path)
        result, ws = self.run_one(Settings(columns=True), header=3)
        self.assertEqual((result.rows, result.cols), (1, 1))
        self.assertIn("A4:A5", ws.merged_cells)
        self.assertEqual(ws["A6"].value, "尾")
        self.assertEqual(ws.row_dimensions[4].height, 34)
        self.assertEqual(ws.column_dimensions["B"].width, 44)

    def test_formulas_and_text(self):
        self.make(["备注", "金额"], [" =1+2", "23.00"], [], [" #N/A", "=B2*2"], ["文本", '=""'])
        result, ws = self.run_one()
        self.assertEqual((ws["A2"].value, ws["A2"].data_type), ("=1+2", "s"))
        self.assertEqual((ws["A4"].value, ws["A4"].data_type), ("#N/A", "s"))
        self.assertEqual((ws["B4"].value, ws["B5"].value), ("=B2*2", '=""'))
        self.assertEqual((result.skipped, result.rows), (1, 0))

    def test_manual_rules(self):
        self.make(["名称", "编号", "备注", "金额"], [" 甲 乙 ", "123", " A\nB ", "120.00"])
        rules = {("名称", 0): Rule("all"), ("编号", 0): Rule(kind="number"),
                 ("备注", 0): Rule("keep", "space"), ("金额", 0): Rule(kind="keep")}
        result, ws = self.run_one(rules=rules)
        self.assertEqual(list(ws.values)[1], ("甲乙", 123, " A B ", "120.00"))
        self.assertEqual(result.numbers, 1)

    def test_disable(self):
        self.make(["金额", "日期"], ["1.00", "2025-06-06"])
        _, ws = self.run_one(Settings(numbers=False, dates=False))
        self.assertEqual(list(ws.values)[1], ("1.00", "2025-06-06"))

    def test_mixed_dates_and_ambiguous(self):
        self.make(["日期"], ["2026-1-3"], ["2026/1/3"], ["2026年1月3日"],
                  [datetime(2026, 1, 3)], ["20260103"], ["03/01/2026"], ["2026.1.3 12:09"])
        result, ws = self.run_one(Settings(default=Rule("all"), date_format="yyyy/mm/dd"))
        self.assertEqual((result.invalid, result.dates), (1, 5))
        for r in range(2, 7):
            self.assertEqual(ws.cell(r, 1).value, datetime(2026, 1, 3))
            self.assertEqual(ws.cell(r, 1).number_format, "yyyy/mm/dd")
        self.assertEqual(ws["A7"].value, "03/01/2026")
        self.assertEqual(ws["A8"].value, datetime(2026, 1, 3, 12, 9))

    def test_title_and_frozen_headers(self):
        book = self.make(["标题"], ["编号", "日期", "金额"], [], ["123", "2024-1-1", "2.00"])
        book.active.merge_cells("A1:C1")
        book.active.freeze_panes = "A3"
        book.save(self.path)
        result, ws = self.run_one(header=0)
        self.assertEqual((result.rows, result.dates, result.numbers), (1, 1, 1))
        self.assertEqual(ws["A3"].value, "123")
        self.assertEqual(ws.freeze_panes, "A3")
        self.assertIn("A1:C1", ws.merged_cells)

    def test_ambiguous_headers(self):
        self.make(["备注", "备注", None], [" A B ", " C D ", " X Y "])
        _, ws = self.run_one(rules={("备注", 2): Rule("all")})
        self.assertEqual(list(ws.values)[1], ("A B", "CD", "X Y"))

    def test_cancel_during_save(self):
        from unittest.mock import patch
        self.make(["金额"], ["1.20"])
        plans = scan_files([self.path])
        save = Workbook.save
        cancelled = False

        def write_and_stop(wb, target):
            nonlocal cancelled
            save(wb, target)
            cancelled = True

        with patch.object(Workbook, "save", write_and_stop), self.assertRaises(TaskCancelled):
            clean_files(plans, reporter=Reporter(is_cancelled=lambda: cancelled))
        self.assertEqual(list(self.root.iterdir()), [self.path])

    def test_across_files(self):
        second = self.root / "另一个文件.xlsx"
        self.make(["备注", "金额"], [" 甲 乙", "12"])
        self.make(["审定价", "备注", "日期"], ["1.2", " A B", "2026.2.3"], path=second)
        plans = scan_files([self.path, second])
        result = clean_files(plans, overrides={("备注", 0): Rule("all")})
        self.assertEqual((len(result.paths), result.numbers, result.dates), (2, 2, 1))
        self.assertEqual(load_workbook(result.paths[0]).active["A2"].value, "甲乙")
        self.assertEqual(load_workbook(result.paths[1]).active["B2"].value, "AB")

    def test_multisheet(self):
        book = self.make(["金额"], ["3.50"])
        book.create_sheet("空表")
        sheet = book.create_sheet("明细")
        sheet.append(["日期"])
        sheet.append(["2026-12-23"])
        book.save(self.path)
        plans = scan_files([self.path], "明细")
        result = clean_files(plans)
        self.assertEqual(load_workbook(result.paths[0]).active["A2"].value, "3.50")
        self.assertEqual((result.numbers, result.dates), (0, 1))
        self.assertEqual(len(scan_files([self.path], None)[0].sheets), 2)
        with self.assertRaises(PrismSheetError):
            scan_files([self.path], "不存在")

    def test_cancel_change_and_conflict(self):
        self.make(["审定价"], ["1.00"])
        plans = scan_files([self.path])
        existing = self.root / "数据_已整理.xlsx"
        existing.write_bytes(b"keep")
        with self.assertRaises(TaskCancelled):
            clean_files(plans, reporter=Reporter(is_cancelled=lambda: True))
        self.assertEqual(len(list(self.root.iterdir())), 2)
        self.assertNotEqual(Path(clean_files(plans).paths[0]), existing)
        self.assertEqual(existing.read_bytes(), b"keep")
        self.path.write_bytes(b"changed")
        with self.assertRaisesRegex(PrismSheetError, "重新识别"):
            clean_files(plans)


if __name__ == "__main__":
    unittest.main()

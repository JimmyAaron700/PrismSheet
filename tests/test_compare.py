"""两表比对的文件级回归测试。"""
import sys
import unittest
from dataclasses import replace
from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from core.common import PrismSheetError, Reporter, TaskCancelled
from core.comparer import CompareOptions, TableSource, compare_tables
from core.excel_guard import ExcelFormulaError


class CompareTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.source = self.root / "两表比对.xlsx"

    def setup_tables(self, left, right, keys=("编号",), fields=None):
        book = openpyxl.Workbook()
        a = book.active
        a.title = "旧"
        a.append(["标题"])
        b = book.create_sheet("新")
        for sheet, rows in ((a, left), (b, right)):
            for row in rows:
                sheet.append(row)
        book.save(self.source)
        book.close()
        return CompareOptions(TableSource(str(self.source), "旧", 2),
                              TableSource(str(self.source), "新"), keys, str(self.root), fields)

    def report(self, options):
        original = self.source.read_bytes()
        result = compare_tables(options)
        self.assertEqual(original, self.source.read_bytes())
        self.assertEqual(Path(result.path).name, "两表比对 (1).xlsx")
        book = openpyxl.load_workbook(result.path)
        self.addCleanup(book.close)
        self.assertEqual(book.sheetnames, ["概览", "新增", "删除", "变更", "重复键", "空键"])
        return result, book

    def test_reordered_composite_and_asymmetric_columns(self):
        options = self.setup_tables(
            [["编号", "地区", "数量", "日期", "旧列"], ["001", "沪", 10, datetime(2026, 1, 1)],
             [], ["001", "苏", 12], ["003", "浙", 5]],
            [["数量", "地区", "编号", "日期", "新列"], [12, "苏", "001"],
             [20, "沪", "001", datetime(2026, 1, 2)], [6, "浙", "004"]],
            ("编号", "地区"))
        r, wb = self.report(options)
        self.assertEqual((r.added, r.removed, r.changed, r.cells, r.unchanged), (1, 1, 1, 2, 1))
        self.assertEqual(list(wb["变更"].values)[1], ("001", "沪", 3, 3, "数量", 10, 20))
        self.assertEqual(wb["删除"]["A2"].value, 6)
        self.assertEqual(wb["新增"]["A2"].value, 4)
        self.assertIn(("仅原表有的列", "旧列"), list(wb["概览"].values))
        self.assertIn(("仅新表有的列", "新列"), list(wb["概览"].values))

    def test_ambiguous_keys_both_directions(self):
        header = ["编号", "区", "金额"]
        options = self.setup_tables(
            [header, [1, "A", 1], [1, "A", 2], [2, "B", 2], [None, "A", 4]],
            [header, [1, "A", 4], [2, "B", 5], [2, "B", 6], [1, "  ", 7]],
            ("编号", "区"))
        r, wb = self.report(options)
        self.assertEqual((r.duplicates, r.empty, r.changed, r.added, r.removed), (6, 2, 0, 0, 0))
        self.assertEqual([row[:2] for row in list(wb["空键"].values)[1:]], [("原表", 6), ("新表", 5)])
        self.assertEqual(wb["重复键"].max_row, 7)

    def test_types_and_text_safety(self):
        header = ["编号", "值"]
        options = self.setup_tables([header, ["001", "NA"], [1, 0], [True, "文本"], ["1", "旧"]],
                                    [header, [1, False], [True, "文本"], ["1", "新"], ["0001", 42]])
        book = openpyxl.load_workbook(self.source)
        book["新"]["B5"] = "=1+1"
        book["新"]["B5"].data_type = "s"
        book.save(self.source)
        book.close()
        r, wb = self.report(options)
        self.assertEqual((r.added, r.removed, r.changed, r.unchanged, r.duplicates), (1, 1, 2, 1, 0))
        self.assertEqual(wb["新增"]["C2"].data_type, "s")
        self.assertEqual(wb["新增"]["C2"].value, "=1+1")
        self.assertEqual(wb["删除"]["C2"].value, "NA")

    def test_formulas_and_selection(self):
        header = ["编号", "值", "说明"]
        options = self.setup_tables([header, ["=1+1", "=2+3", "旧"]],
                                    [header, [2, 5, "新"]], fields=("值",))
        r, _ = self.report(options)
        self.assertEqual((r.unchanged, r.changed), (1, 0))

    def test_unresolved_formula(self):
        options = self.setup_tables([["编号"], ["=UNKNOWN_FUNC(1)"]], [["编号"]])
        with self.assertRaises(ExcelFormulaError):
            compare_tables(options)
        self.assertEqual(list(self.root.iterdir()), [self.source])

    def test_header_only_and_keys_only(self):
        options = self.setup_tables([["编号"]], [["编号"], ["0001"]])
        r, _ = self.report(options)
        self.assertEqual((r.added, r.removed, r.cells), (1, 0, 0))

    def test_bad_columns(self):
        for left, keys in (([["编号", "编号"]], ("编号",)), ([["编号"]], ()),
                           ([["编号"]], ("缺失",)), ([["编号"], [1, 2]], ("编号",))):
            with self.subTest(left=left, keys=keys), self.assertRaises(PrismSheetError):
                compare_tables(self.setup_tables(left, [["编号"]], keys))
        self.assertEqual(list(self.root.iterdir()), [self.source])

    def test_stale_header(self):
        options = self.setup_tables([["编号", "值"]], [["编号", "值"]])
        old = replace(options.old, expected_columns=("编号", "旧字段"))
        with self.assertRaisesRegex(PrismSheetError, "表头已变化"):
            compare_tables(replace(options, old=old))

    def test_cancel_before_save(self):
        options = self.setup_tables([["编号"], ["0001"]], [["编号"]])
        progress = []
        reporter = Reporter(progress=lambda i, total: progress.append(i),
                            is_cancelled=lambda: 3 in progress)
        with self.assertRaises(TaskCancelled):
            compare_tables(options, reporter)
        self.assertEqual(list(self.root.iterdir()), [self.source])


if __name__ == "__main__":
    unittest.main()

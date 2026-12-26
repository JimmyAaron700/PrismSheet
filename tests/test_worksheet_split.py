"""按工作表拆分回归测试。"""
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

import openpyxl
from openpyxl.styles import Font

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from core.common import PrismSheetError, Reporter, TaskCancelled
from core.excel_guard import ExcelFormulaError, FORMULA_BLOCK_ALL
from core.splitter import MODE_WORKSHEETS, SplitOptions, scan_worksheets, split_file


class WorksheetTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.source = self.root / "总表.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "总表"
        ws.merge_cells("B2:D2")
        ws["B2"] = "标题"
        ws["B2"].font = Font(bold=True)
        ws["B4"] = "=原始!A1+1"
        ws["C4"] = "=文本"
        ws["C4"].data_type = "s"
        ws["D4"] = "#N/A"
        ws["D4"].data_type = "s"
        ws["D4"].font = Font(bold=True)
        ws.freeze_panes = "B3"
        ws.column_dimensions["B"].width = 26
        ws.row_dimensions[2].height = 32
        data = wb.create_sheet("原始")
        data.sheet_state = "veryHidden"
        data["A1"] = 3
        wb.create_sheet("空白")["E8"].number_format = "0%"
        wb.create_sheet("A|B")["A1"] = 0
        wb.create_sheet("A_B")["A1"] = False
        wb.create_sheet("公式")["A1"] = "=1+2"
        wb.save(self.source)
        wb.close()

    def options(self, names=None):
        return SplitOptions(str(self.source), mode=MODE_WORKSHEETS, output_dir=str(self.root),
                            selected_sheets=names)

    def test_default(self):
        before = self.source.read_bytes()
        old = self.root / "A_B.xlsx"
        old.write_bytes(b"old")
        result = split_file(self.options())
        self.assertEqual(list(result.rows_by_group), ["总表", "A|B", "A_B", "公式"])
        self.assertEqual([Path(p).name for p in result.outputs],
                         ["总表 (1).xlsx", "A_B (1).xlsx", "A_B (2).xlsx", "公式.xlsx"])
        self.assertEqual(self.source.read_bytes(), before)
        self.assertEqual(old.read_bytes(), b"old")
        book = openpyxl.load_workbook(result.outputs[0])
        self.assertEqual(book.sheetnames, ["总表"])
        ws = book.active
        self.assertEqual(ws["B4"].value, 4)
        self.assertEqual(ws["C4"].data_type, "s")
        self.assertEqual(ws["C4"].value, "=文本")
        self.assertTrue(ws["B2"].font.bold and ws["D4"].font.bold)
        self.assertEqual(ws["D4"].data_type, "s")
        self.assertEqual(ws["D4"].value, "#N/A")
        self.assertIn("B2:D2", ws.merged_cells)
        self.assertEqual(ws.freeze_panes, "B3")
        self.assertEqual(ws.column_dimensions["B"].width, 26)
        self.assertEqual(ws.row_dimensions[2].height, 32)
        book.close()

    def test_explicit(self):
        choices = scan_worksheets(str(self.source), Reporter())
        self.assertTrue(choices[1].hidden and choices[2].empty)
        result = split_file(self.options(["原始", "空白"]))
        self.assertEqual(result.groups, 2)
        for path in result.outputs:
            book = openpyxl.load_workbook(path)
            self.assertEqual(book.active.sheet_state, "visible")
            self.assertEqual(book.sheetnames, [Path(path).stem])
            book.close()

    def test_validation(self):
        for names in ([], ["不存在"], ["原始", "原始"]):
            with self.assertRaises(PrismSheetError):
                split_file(self.options(names))

    def test_block_and_cancel(self):
        options = self.options(["原始", "公式"])
        options.formula_policy = FORMULA_BLOCK_ALL
        with self.assertRaises(ExcelFormulaError):
            split_file(options)
        self.assertEqual(list(self.root.iterdir()), [self.source])
        progress = []
        reporter = Reporter(progress=lambda i, n: progress.append(i), is_cancelled=lambda: bool(progress))
        with self.assertRaises(TaskCancelled):
            split_file(options, reporter)
        self.assertEqual(list(self.root.iterdir()), [self.source])


if __name__ == "__main__":
    unittest.main()

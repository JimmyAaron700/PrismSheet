"""跨模块文件级回归，用临时源文件生成、重开并核对实际产物。"""
import sys
import unittest
from contextlib import closing
from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from core.common import (
    PrismSheetError, Reporter, TaskCancelled, read_sheet_names, sanitize_filename,
)
from core.comparer import CompareOptions, TableSource, compare_tables, headers
from core.excel_guard import (
    ExcelFormulaError, FORMULA_BLOCK_ALL, detect_header_row, inspect_and_resolve_sheet,
    inspect_split_column,
)
from core.merger import MergeOptions, merge_files
from core.renamer import STATUS_ERROR, RenameRules, build_plan, execute_plan
from core.splitter import MODE_SHEETS, MODE_WORKSHEETS, SplitOptions, split_file
from workers.split_worker import ColumnScanWorker


class RegressionTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.src = str(self.root / "样本.xlsx")
        self.out = str(self.root / "结果.xlsx")

    def table(self, *rows, edit=None):
        with closing(Workbook()) as book:
            for row in rows:
                book.active.append(row)
            if edit:
                edit(book.active)
            book.save(self.src)

    def test_mixed_bool_numbers_survive_merge_split_preview(self):
        values = [True, 1, False, 0, "001", "NA", "NULL"]
        self.table(["分组"], *[[v] for v in values])
        preview = inspect_split_column(self.src, "Sheet", 1, "分组")
        self.assertEqual(preview.group_count, len(values))
        for style in (False, True):
            merged = merge_files(MergeOptions([self.src], self.out, keep_style=style))
            with closing(load_workbook(merged.output_path)) as book:
                self.assertEqual([(c.data_type, c.value) for c in book.active["A"][1:]],
                                 list(zip("bnbnsss", values)))
            split = split_file(SplitOptions(self.src, split_column="分组", keep_style=style,
                                            mode=MODE_SHEETS, output_path=self.out))
            self.assertEqual(split.rows_by_group, {str(v): 1 for v in values})

    def test_error_like_text_and_gridlines(self):
        def edit(ws):
            ws["B2"].data_type = "s"
            ws.merge_cells("B2:B3")
        self.table(["组", "备注"], ["甲", "#N/A"], ["乙"], edit=edit)
        result = split_file(SplitOptions(self.src, split_column="组", keep_style=True,
                                         mode=MODE_SHEETS, output_path=self.out))
        with closing(load_workbook(result.outputs[0])) as book:
            for sheet in book:
                self.assertEqual((sheet["B2"].value, sheet["B2"].data_type), ("#N/A", "s"))
                self.assertIsNone(sheet.sheet_view.showGridLines)
        merged = merge_files(MergeOptions([self.src], self.out, keep_style=True))
        inspect_and_resolve_sheet(merged.output_path)

    def test_formula_headers_in_scan_preview_and_compare(self):
        self.table(['="编号"', '="部门"'], ["001", "甲"], ["002", "乙"])
        source = TableSource(self.src, "Sheet")
        self.assertEqual(headers(source), ("编号", "部门"))
        scan = ColumnScanWorker(self.src, "Sheet", 1)
        self.assertEqual(scan.work(Reporter()), ["编号", "部门"])
        self.assertEqual(detect_header_row(self.src), (1, ["编号", "部门"]))
        result = compare_tables(CompareOptions(source, source, ("编号",), str(self.root)))
        self.assertEqual(result.unchanged, 2)

    def test_rectangular_merged_key_uses_top_left(self):
        self.table(["区域", "小组", "金额"], ["东", None, 1], [None, None, 2],
                   [None, "西", 3], edit=lambda ws: ws.merge_cells("A2:B3"))
        self.assertEqual(dict(inspect_split_column(self.src, "Sheet", 1, "小组").top_groups),
                         {"东": 2, "西": 1})
        for style in (False, True):
            result = split_file(SplitOptions(self.src, split_column="小组", keep_style=style,
                                             mode=MODE_SHEETS, output_path=self.out))
            self.assertEqual(result.rows_by_group, {"东": 2, "西": 1})

    def test_equivalent_formula_date_and_empty_text(self):
        def edit(ws):
            other = ws.parent.create_sheet("新")
            other.append(["编号", "日期", "备注"])
            other.append([1, "=DATE(2026,1,1)+1", '=IF(TRUE,"","提示")'])
            other["B2"].number_format = "yyyy-mm-dd"
        self.table(["编号", "日期", "备注"], [1, datetime(2026, 1, 2)], edit=edit)
        opts = CompareOptions(TableSource(self.src, "Sheet"), TableSource(self.src, "新"),
                              ("编号",), str(self.root))
        self.assertEqual(compare_tables(opts).unchanged, 1)

    def test_chartsheet_does_not_shift_formula_audit(self):
        def chart(ws):
            bar = BarChart()
            bar.add_data(Reference(ws, min_col=1, min_row=2, max_row=3))
            ws.parent.create_chartsheet("图表", 0).add_chart(bar)
        self.table(["编号"], [1], ["=1+1"], edit=chart)
        self.assertEqual(read_sheet_names(self.src), ["Sheet"])
        for style in (False, True):
            with self.assertRaises(ExcelFormulaError):
                merge_files(MergeOptions([self.src], self.out, keep_style=style,
                                         formula_policy=FORMULA_BLOCK_ALL))
            result = merge_files(MergeOptions([self.src], self.out, keep_style=style,
                                              merge_all_sheets=True))
            self.assertEqual((result.sheets_written, result.rows_written), (1, 2))
            with closing(load_workbook(result.output_path)) as book:
                self.assertEqual(book.active["A3"].value, 2)

    def test_cancel_during_final_progress(self):
        self.table(["列"], ["甲"], ["乙"])
        for style in (False, True):
            for action in (
                lambda r: merge_files(MergeOptions([self.src], self.out, keep_style=style), r),
                lambda r: split_file(SplitOptions(self.src, split_column="列", mode=MODE_SHEETS,
                                                  output_path=self.out, keep_style=style), r),
            ):
                progress = []
                reporter = Reporter(progress=lambda n, total: progress.append(n == total),
                                    is_cancelled=lambda: any(progress))
                with self.assertRaises(TaskCancelled):
                    action(reporter)
                self.assertEqual(list(self.root.iterdir()), [Path(self.src)])

    def test_racing_output_never_overwritten(self):
        self.table(["列"], [1])
        for style in (False, True):
            target = self.root / f"竞态{style}.xlsx"
            reporter = Reporter(progress=lambda *_: target.write_bytes(b"other"))
            with self.assertRaises(PrismSheetError):
                merge_files(MergeOptions([self.src], str(target), keep_style=style), reporter)
            self.assertEqual(target.read_bytes(), b"other")

    def test_distant_style_does_not_use_last_column(self):
        def edit(ws):
            ws["XFD50000"].number_format = "0.00"
        self.table(["编号", "组"], [1, "甲"], [], [2, "乙"], edit=edit)
        for style in (False, True):
            result = merge_files(MergeOptions([self.src], self.out, keep_style=style,
                                              add_source_column=True))
            with closing(load_workbook(result.output_path)) as book:
                self.assertEqual((book.active.max_row, book.active.max_column), (4, 3))
                self.assertEqual(book.active["C4"].value, "样本")
            split = split_file(SplitOptions(self.src, split_column="组", keep_style=style,
                                            mode=MODE_SHEETS, output_path=self.out))
            self.assertEqual(split.rows_by_group, {"甲": 1, "乙": 1, "未分类": 1})

    def test_windows_reserved_names_and_unicode_lengths(self):
        self.table(["编号"], [1])
        for name in ("CON.数据", "NUL .备份", "LPT².记录", "😀" * 128):
            with self.subTest(name=name):
                plan = build_plan([self.src], RenameRules(find_text="样本", replace_text=name))
                self.assertEqual(plan[0].status, STATUS_ERROR)
        self.assertEqual(sanitize_filename("CON.v2.明细"), "_CON.v2.明细")
        self.assertNotEqual(sanitize_filename("CONabc", max_length=3), "CON")
        self.assertLessEqual(len(sanitize_filename("😀" * 150).encode("utf-16-le")), 400)

    def test_invalid_rename_plan_is_atomic(self):
        files = [self.root / name for name in ("a.txt", "ab.txt")]
        for path in files:
            path.touch()
        plan = build_plan(files, RenameRules(find_text="a"))
        with self.assertRaises(PrismSheetError):
            execute_plan(plan)
        self.assertTrue(all(p.exists() for p in files))

    def test_rollback_reports_occupied_original_and_keeps_both_files(self):
        original = self.root / "旧.txt"
        original.write_bytes(b"source")
        plan = build_plan([original], RenameRules(prefix="新"))

        def race(step, total):
            if step == 1:
                original.write_bytes(b"other")
                Path(plan[0].target_path).write_bytes(b"new")

        with self.assertRaisesRegex(PrismSheetError, "未能安全还原") as caught:
            execute_plan(plan, Reporter(progress=race))
        self.assertEqual(original.read_bytes(), b"other")
        self.assertEqual(Path(plan[0].target_path).read_bytes(), b"new")
        saved, = self.root.glob(".prismsheet_tmp_*")
        self.assertEqual(saved.read_bytes(), b"source")
        self.assertIn(str(saved), str(caught.exception))

    def test_sheet_name_case_only(self):
        def edit(ws):
            ws.title = "中转"
            ws.title = "sheet"
        self.table(["编号"], [1], edit=edit)
        self.assertEqual(read_sheet_names(self.src), ["sheet"])
        result = split_file(SplitOptions(self.src, mode=MODE_WORKSHEETS, output_dir=str(self.root)))
        with closing(load_workbook(result.outputs[0])) as book:
            self.assertEqual(book.sheetnames, ["sheet"])

    def test_formula_references(self):
        self.table(["文本", "逻辑"], ["12", True],
                   ["=COUNTBLANK(D8:D12)", "=SUM(A2,B2,3)", '=COUNTA("",A2)',
                    "=sheet!B2", "=IFERROR(LEFT(A2,-1),99)", "=TRUE()"])
        report = inspect_and_resolve_sheet(self.src)
        self.assertEqual([report.overrides[3, i] for i in range(1, 7)], [5, 3, 2, True, 99, True])

    def test_excel_rounding_text_and_logical_values(self):
        formulas = [
            "=ROUNDUP(1.1,2)", "=ROUNDDOWN(1.15,2)", "=ROUNDUP(-1.01,1)",
            '=TEXT(123,"000000")', '=TEXT(2.5,"0")', '=TEXT(1.125,"0.00")',
            '=TEXT(0.125,"0%")', '=TEXT(1234.5,"#,##0.00")', "=FALSE()",
            '=IFERROR(RIGHT("abc",-1),77)', "=IF(FALSE,1,)", "=A9", '=TRUE="TRUE"',
        ]
        self.table(formulas)
        actual = inspect_and_resolve_sheet(self.src).overrides
        expected = [1.1, 1.15, -1.1, "000123", "3", "1.13", "13%", "1,234.50",
                    False, 77, 0, 0, False]
        for i, value in enumerate(expected, 1):
            with self.subTest(formula=formulas[i - 1]):
                self.assertEqual(actual[1, i], value)
                self.assertIs(type(actual[1, i]), type(value))

    def test_excel_conditional_aggregates(self):
        self.table(["类别", "值"], ["12", True], ["甲", 10], ["乙", 20], ["甲", 30],
                   ['=SUMIF(A3:A5,"甲",B3)', '=AVERAGEIF(A3:A5,"甲",B3)',
                    '=SUMIFS(B3:B5,A3:A5,"甲")', '=COUNTIF(B3:B5,"10")',
                    '=COUNTIF(B3:B5,"*")', '=COUNTIF(A2:B2,">0")', '=COUNTIF(A2:B2,"*")',
                    '=COUNT(A2,B2)', '=IFERROR(SUMIFS(B3:B5,A3:A4,"甲"),-1)'])
        actual = inspect_and_resolve_sheet(self.src).overrides
        self.assertEqual([actual[6, i] for i in range(1, 10)], [40, 20, 40, 1, 0, 0, 1, 0, -1])

    def test_uncached_formula_budget_is_per_cell(self):
        self.table(["结果"], *[["=1+2"] for _ in range(8500)])
        report = inspect_and_resolve_sheet(self.src)
        self.assertEqual(report.evaluated_formula_count, 8500)
        self.assertEqual(report.overrides[8501, 1], 3)

    def test_iferror_cannot_hide_unsupported_or_circular_formulas(self):
        for expression in ("UNKNOWN(1)", "A2", "SUM(A3:A99999)"):
            self.table(["值"], [f"=IFERROR({expression},0)"])
            with self.subTest(expression=expression), self.assertRaises(ExcelFormulaError):
                inspect_and_resolve_sheet(self.src)
        self.table(["值"], ["=IFERROR(1/0,8)"])
        self.assertEqual(inspect_and_resolve_sheet(self.src).overrides[(2, 1)], 8)


if __name__ == "__main__":
    unittest.main()

# -*- coding: utf-8 -*-
"""公式求值/拦截、表格非法输入防护与新增便捷功能回归测试（仅用标准库 unittest）。

运行方式：
    .venv\\Scripts\\python.exe tests\\test_formula_and_validation.py
"""

from __future__ import annotations

import math
import os
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from core.common import PrismSheetError, Reporter, read_dataframe  # noqa: E402
from core.excel_guard import (  # noqa: E402
    EXCEL_CELL_MAX_CHARS,
    FORMULA_BLOCK_ALL,
    FORMULA_EVALUATE_OR_BLOCK,
    FORMULA_EVALUATE_OR_WARN,
    ExcelFormulaError,
    detect_header_row,
    inspect_and_resolve_sheet,
    inspect_split_column,
    sanitize_cell_value,
)
from core.merger import MODE_MULTI_SHEET, MODE_SINGLE_SHEET, MergeOptions, merge_files  # noqa: E402
from core.renamer import (  # noqa: E402
    STATUS_ERROR,
    STATUS_OK,
    RenameRules,
    build_plan,
    build_undo_plan,
    execute_plan,
)
from core.splitter import MODE_FILES, MODE_SHEETS, SplitOptions, split_file  # noqa: E402


def make_reporter():
    logs = []

    def log(msg, level="info"):
        logs.append((level, str(msg)))

    return Reporter(log=log), logs


class FormulaAndValidationTests(unittest.TestCase):
    def setUp(self) -> None:
        base = os.environ.get("PRISMSHEET_TEST_TMP", "").strip()
        if base:
            Path(base).mkdir(parents=True, exist_ok=True)
        self.root = Path(tempfile.mkdtemp(prefix="prismsheet_guard_", dir=base or None))

    def tearDown(self) -> None:
        shutil.rmtree(self.root, ignore_errors=True)

    # ------------------------------------------------------------------
    # 1. 未缓存公式本地安全求值（双引擎 × 合并/拆分 + 表头公式 + 跨表引用）
    # ------------------------------------------------------------------
    def test_uncached_formulas_evaluated_in_merge_and_split(self) -> None:
        src = self.root / "uncached_formulas.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "主表"
        ws.append(["数量", "单价", "折扣率", "金额", "等级", "部门", "跨表系数"])
        ws.append([2, 50, 0.1, "=A2*B2*(1-C2)", '=IF(D2>=80,"高","低")', '=CONCAT("华东","-A")', "=参数!B2"])
        ws.append([1, 30, 0.0, "=A3*B3", '=IFERROR(100/A3, 0)', '=LEFT("华南区",2)', "=VLOOKUP(\"华南\",参数!A2:B3,2,FALSE)"])
        ws.append([4, 25, 0.2, "=SUM(A2:A3)+80", '=MID("ABCDEF",2,3)', "华东-A", "=AVERAGE(A2:A3)"])

        ref = wb.create_sheet("参数")
        ref.append(["区", "系数"])
        ref.append(["华东", 1.25])
        ref.append(["华南", 1.5])
        wb.save(src)
        wb.close()

        for keep_style in (False, True):
            engine = "fidelity" if keep_style else "fast"
            with self.subTest(operation="merge", engine=engine):
                out = self.root / f"eval_merge_{engine}.xlsx"
                reporter, logs = make_reporter()
                res = merge_files(
                    MergeOptions(
                        files=[str(src)],
                        output_path=str(out),
                        mode=MODE_SINGLE_SHEET,
                        keep_style=keep_style,
                    ),
                    reporter,
                )
                self.assertEqual(res.rows_written, 3)
                self.assertTrue(any("本地计算" in m for _l, m in logs))
                check_wb = load_workbook(out, data_only=False)
                try:
                    cws = check_wb.active
                    self.assertEqual(cws["D2"].value, 90)
                    self.assertEqual(cws["E2"].value, "高")
                    self.assertEqual(cws["F2"].value, "华东-A")
                    self.assertEqual(cws["G2"].value, 1.25)
                    self.assertEqual(cws["E3"].value, 100)
                    self.assertEqual(cws["F3"].value, "华南")
                    self.assertEqual(cws["G3"].value, 1.5)
                    self.assertEqual(cws["D4"].value, 83)
                    self.assertEqual(cws["E4"].value, "BCD")
                    self.assertEqual(cws["G4"].value, 1.5)
                    for r in range(2, 5):
                        for c in range(1, 8):
                            self.assertNotEqual(cws.cell(r, c).data_type, "f")
                finally:
                    check_wb.close()

            with self.subTest(operation="split", engine=engine):
                out = self.root / f"eval_split_{engine}.xlsx"
                res = split_file(
                    SplitOptions(
                        source_path=str(src),
                        sheet_name="主表",
                        split_column="部门",
                        mode=MODE_SHEETS,
                        keep_style=keep_style,
                        output_path=str(out),
                    )
                )
                self.assertEqual(res.rows_by_group, {"华东-A": 2, "华南": 1})
                check_wb = load_workbook(out, data_only=False)
                try:
                    self.assertEqual(check_wb["华东-A"]["D2"].value, 90)
                    self.assertEqual(check_wb["华南"]["G2"].value, 1.5)
                finally:
                    check_wb.close()

    def test_header_formula_evaluated(self) -> None:
        src = self.root / "header_formula.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "数据"
        ws.append(['="订单" & "编号"', "金额"])
        ws.append(["ORD-1", 200])
        wb.save(src)
        wb.close()

        audit = inspect_and_resolve_sheet(src, "数据")
        df = read_dataframe(src, "数据", 1, overrides=audit.overrides)
        self.assertEqual(list(df.columns), ["订单编号", "金额"])

    # ------------------------------------------------------------------
    # 2. 公式错误、循环引用、外部工作簿、未知函数、严格禁用策略
    # ------------------------------------------------------------------
    def test_formula_errors_and_unsafe_formulas_blocked_or_warned(self) -> None:
        div_zero = self.root / "div_zero.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "数据"
        ws.append(["A", "B"])
        ws.append([10, "=A2/0"])
        wb.save(div_zero)
        wb.close()

        with self.assertRaises(ExcelFormulaError) as ctx:
            merge_files(
                MergeOptions(
                    files=[str(div_zero)],
                    output_path=str(self.root / "blocked_div.xlsx"),
                    formula_policy=FORMULA_EVALUATE_OR_BLOCK,
                )
            )
        self.assertIn("B2", str(ctx.exception))
        self.assertIn("#DIV/0!", str(ctx.exception))

        reporter, logs = make_reporter()
        res = merge_files(
            MergeOptions(
                files=[str(div_zero)],
                output_path=str(self.root / "warned_div.xlsx"),
                formula_policy=FORMULA_EVALUATE_OR_WARN,
            ),
            reporter,
        )
        self.assertEqual(res.rows_written, 1)
        self.assertTrue(any(lvl == "warn" and "#DIV/0!" in msg for lvl, msg in logs))

        # 循环引用
        cycle = self.root / "cycle.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.append(["A", "B"])
        ws.append(["=B2", "=A2"])
        wb.save(cycle)
        wb.close()
        with self.assertRaises(ExcelFormulaError) as ctx:
            inspect_and_resolve_sheet(cycle, None, policy=FORMULA_EVALUATE_OR_BLOCK)
        self.assertIn("循环引用", str(ctx.exception))

        # 外部工作簿引用
        ext = self.root / "external.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.append(["A"])
        ws.append(["='[Book2.xlsx]Sheet1'!A1"])
        wb.save(ext)
        wb.close()
        with self.assertRaises(ExcelFormulaError) as ctx:
            inspect_and_resolve_sheet(ext, None, policy=FORMULA_EVALUATE_OR_BLOCK)
        self.assertIn("外部工作簿", str(ctx.exception))

        # 未知函数
        unk = self.root / "unknown_fn.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.append(["A"])
        ws.append(["=NOT_EXIST_FN(123)"])
        wb.save(unk)
        wb.close()
        with self.assertRaises(ExcelFormulaError) as ctx:
            inspect_and_resolve_sheet(unk, None, policy=FORMULA_EVALUATE_OR_BLOCK)
        self.assertIn("不支持的函数", str(ctx.exception))

        # FORMULA_BLOCK_ALL 严格阻止正常公式
        normal_formula = self.root / "normal_formula.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.append(["A", "B"])
        ws.append([1, "=A2+1"])
        wb.save(normal_formula)
        wb.close()
        with self.assertRaises(ExcelFormulaError) as ctx:
            merge_files(
                MergeOptions(
                    files=[str(normal_formula)],
                    output_path=str(self.root / "block_all.xlsx"),
                    formula_policy=FORMULA_BLOCK_ALL,
                )
            )
        self.assertIn("禁止含公式文件", str(ctx.exception))

    # ------------------------------------------------------------------
    # 3. 表格非法输入防护：=文本防注入 / 控制字符 / 超长文本 / NA 保留 / 加密 / .xls 错误码
    # ------------------------------------------------------------------
    def test_equals_prefixed_text_stays_string_not_formula(self) -> None:
        src = self.root / "eq_text.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "数据"
        ws.append(["编号", "备注"])
        c1 = ws.cell(2, 2)
        c1.value = "=待核对"
        c1.data_type = "s"
        ws.cell(2, 1, "A")
        c2 = ws.cell(3, 2)
        c2.value = "=CMD|'/C calc'!A0"
        c2.data_type = "s"
        ws.cell(3, 1, "A")
        wb.save(src)
        wb.close()

        for keep_style in (False, True):
            out = self.root / f"eq_merge_{keep_style}.xlsx"
            merge_files(
                MergeOptions(
                    files=[str(src)],
                    output_path=str(out),
                    keep_style=keep_style,
                )
            )
            check_wb = load_workbook(out, data_only=False)
            try:
                cws = check_wb.active
                self.assertEqual(cws["B2"].value, "=待核对")
                self.assertEqual(cws["B2"].data_type, "s")
                self.assertEqual(cws["B3"].value, "=CMD|'/C calc'!A0")
                self.assertEqual(cws["B3"].data_type, "s")
            finally:
                check_wb.close()

    def test_control_chars_inf_and_overlong_text_sanitized(self) -> None:
        cleaned, reason = sanitize_cell_value("abc\x00\x07\x1bdef")
        self.assertEqual(cleaned, "abcdef")
        self.assertIsNotNone(reason)

        inf_val, inf_reason = sanitize_cell_value(float("inf"))
        self.assertIsNone(inf_val)
        self.assertIsNotNone(inf_reason)

        huge = "字" * (EXCEL_CELL_MAX_CHARS + 50)
        trunc_val, trunc_reason = sanitize_cell_value(huge)
        self.assertEqual(len(trunc_val), EXCEL_CELL_MAX_CHARS)
        self.assertIsNotNone(trunc_reason)

        # 通过极速与保真写入，确保含非法控制字符和超长文本不崩溃
        src = self.root / "dirty_text.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "数据"
        ws.append(["分组", "文本"])
        ws.append(["A", "正常"])
        wb.save(src)
        wb.close()

        with mock.patch("core.merger.read_dataframe") as patched_read:
            import pandas as pd

            patched_read.return_value = pd.DataFrame(
                {"分组": ["A"], "文本": ["bad\x00\x07text_" + "X" * (EXCEL_CELL_MAX_CHARS + 10)]}
            )
            reporter, logs = make_reporter()
            out = self.root / "sanitized_fast.xlsx"
            merge_files(
                MergeOptions(files=[str(src)], output_path=str(out), keep_style=False),
                reporter,
            )
            self.assertTrue(out.is_file())
            self.assertTrue(any(lvl == "warn" and "清理" in msg for lvl, msg in logs))
            wb = load_workbook(out, read_only=True)
            try:
                val = wb.active["B2"].value
                self.assertNotIn("\x00", val)
                self.assertEqual(len(val), EXCEL_CELL_MAX_CHARS)
            finally:
                wb.close()

    def test_na_null_none_strings_preserved_in_fast_engine(self) -> None:
        src = self.root / "na_strings.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "数据"
        ws.append(["部门", "代码"])
        ws.append(["NA", "NULL"])
        ws.append(["None", "N/A"])
        ws.append([None, "ok"])
        wb.save(src)
        wb.close()

        out = self.root / "na_split.xlsx"
        res = split_file(
            SplitOptions(
                source_path=str(src),
                sheet_name="数据",
                split_column="部门",
                mode=MODE_SHEETS,
                keep_style=False,
                output_path=str(out),
            )
        )
        self.assertEqual(res.rows_by_group, {"NA": 1, "None": 1, "未分类": 1})
        wb = load_workbook(out, read_only=True)
        try:
            self.assertEqual(wb["NA"]["B2"].value, "NULL")
            self.assertEqual(wb["None"]["B2"].value, "N/A")
        finally:
            wb.close()

    def test_encrypted_ole_and_xls_error_cell_blocked(self) -> None:
        enc = self.root / "encrypted.xlsx"
        enc.write_bytes(
            b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
            + b"\x00" * 64
            + "EncryptedPackage".encode("utf-16-le")
            + b"\x00" * 64
        )
        with self.assertRaises(PrismSheetError) as ctx:
            merge_files(MergeOptions(files=[str(enc)], output_path=str(self.root / "out.xlsx")))
        self.assertIn("密码", str(ctx.exception))

        fake_xls = self.root / "err.xls"
        fake_xls.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 64)
        book = mock.Mock()
        book.sheet_names.return_value = ["Sheet1"]
        sheet = book.sheet_by_name.return_value
        sheet.nrows = 2
        sheet.row_types.side_effect = lambda r: [1, 1] if r == 0 else [2, 5]  # 5 = XL_CELL_ERROR
        sheet.cell_value.return_value = 0x07  # #DIV/0!
        with mock.patch("xlrd.open_workbook", return_value=book):
            with self.assertRaises(ExcelFormulaError) as ctx:
                inspect_and_resolve_sheet(fake_xls, "Sheet1", policy=FORMULA_EVALUATE_OR_BLOCK)
            self.assertIn("#DIV/0!", str(ctx.exception))
            self.assertIn("B2", str(ctx.exception))

    # ------------------------------------------------------------------
    # 4. 智能表头探测、拆分预览、合并全部 Sheet、重命名大小写与安全撤销
    # ------------------------------------------------------------------
    def test_detect_header_row_and_split_preview(self) -> None:
        src = self.root / "titled.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "台账"
        ws.merge_cells("A1:D1")
        ws["A1"] = "2026年大众燃气工程台账（汇总表）"
        ws.append([])  # 第 2 行空行
        ws.append(["单号", "区域", "金额", "日期"])
        ws.append(["G-01", "浦东", 1000, "2026-01-01"])
        ws.append(["G-02", "徐汇", 2000, "2026-01-02"])
        ws.append(["G-03", "浦东", 3000, "2026-01-03"])
        wb.save(src)
        wb.close()

        row_num, cols = detect_header_row(src, "台账")
        self.assertEqual(row_num, 3)
        self.assertEqual(cols, ["单号", "区域", "金额", "日期"])

        preview = inspect_split_column(str(src), "台账", 3, "区域")
        self.assertEqual(preview.total_rows, 3)
        self.assertEqual(preview.group_count, 2)
        self.assertEqual(dict(preview.top_groups), {"浦东": 2, "徐汇": 1})

    def test_merge_all_sheets_both_modes_and_engines(self) -> None:
        book = self.root / "multi_tab.xlsx"
        wb = Workbook()
        ws1 = wb.active
        ws1.title = "一月"
        ws1.append(["项目", "金额"])
        ws1.append(["甲", 100])
        ws2 = wb.create_sheet("二月")
        ws2.append(["项目", "金额"])
        ws2.append(["乙", 200])
        wb.save(book)
        wb.close()

        for keep_style in (False, True):
            out_a = self.root / f"all_a_{keep_style}.xlsx"
            res_a = merge_files(
                MergeOptions(
                    files=[str(book)],
                    output_path=str(out_a),
                    mode=MODE_SINGLE_SHEET,
                    keep_style=keep_style,
                    add_source_column=True,
                    merge_all_sheets=True,
                )
            )
            self.assertEqual(res_a.rows_written, 2)
            self.assertEqual(res_a.files_processed, 1)
            check = load_workbook(out_a, read_only=True)
            try:
                self.assertEqual(check.active["C2"].value, "multi_tab - 一月")
                self.assertEqual(check.active["C3"].value, "multi_tab - 二月")
            finally:
                check.close()

            out_b = self.root / f"all_b_{keep_style}.xlsx"
            res_b = merge_files(
                MergeOptions(
                    files=[str(book)],
                    output_path=str(out_b),
                    mode=MODE_MULTI_SHEET,
                    keep_style=keep_style,
                    merge_all_sheets=True,
                )
            )
            self.assertEqual(res_b.sheets_written, 2)
            check = load_workbook(out_b, read_only=True)
            try:
                self.assertEqual(check.sheetnames, ["multi_tab - 一月", "multi_tab - 二月"])
            finally:
                check.close()

    def test_rename_case_mode_undo_and_max_path_guard(self) -> None:
        work = self.root / "rn"
        work.mkdir()
        f1 = work / "ReportA.xlsx"
        f2 = work / "ReportB.xlsx"
        f1.write_text("a", encoding="utf-8")
        f2.write_text("b", encoding="utf-8")

        plan = build_plan(
            [str(f1), str(f2)],
            RenameRules(prefix="2026_", case_mode="lower"),
        )
        self.assertTrue(all(it.status == STATUS_OK for it in plan))
        self.assertEqual([it.new_name for it in plan], ["2026_reporta.xlsx", "2026_reportb.xlsx"])
        res = execute_plan(plan)
        self.assertEqual(res.renamed, 2)
        self.assertTrue((work / "2026_reporta.xlsx").is_file())

        undo_plan = build_undo_plan(plan)
        self.assertTrue(all(it.status == STATUS_OK for it in undo_plan))
        undo_res = execute_plan(undo_plan)
        self.assertEqual(undo_res.renamed, 2)
        self.assertEqual(sorted(os.listdir(work)), ["ReportA.xlsx", "ReportB.xlsx"])

        # Windows 完整路径长度上限校验（确保文件名 <= 255，同时完整路径 > 259）
        if os.name == "nt":
            long_prefix = "x" * max(10, 270 - len(str(f1)))
            too_long = build_plan([str(f1)], RenameRules(prefix=long_prefix))
            self.assertEqual(too_long[0].status, STATUS_ERROR)
            self.assertIn("259", too_long[0].message)


if __name__ == "__main__":
    unittest.main(verbosity=2)

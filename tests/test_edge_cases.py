# -*- coding: utf-8 -*-
"""PrismSheet 发布前极端脏数据回归测试。

直接使用 .venv 运行：
    python tests/test_edge_cases.py

不依赖 pytest，也不修改 tests/test_core.py。所有工作簿均在临时目录中生成。
"""

from __future__ import annotations

import os
import re
import shutil
import stat
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from core.common import PrismSheetError, Reporter  # noqa: E402
from core.merger import MODE_MULTI_SHEET, MODE_SINGLE_SHEET, MergeOptions, merge_files  # noqa: E402
from core.renamer import (  # noqa: E402
    STATUS_CONFLICT,
    STATUS_OK,
    RenameRules,
    build_plan,
    execute_plan,
)
from core.splitter import MODE_SHEETS, SplitOptions, split_file  # noqa: E402


IDENTIFIERS = ["001234", "123456789012345678", "000000000000000001"]


def make_reporter():
    logs = []

    def log(message, level="info"):
        logs.append((level, message))

    return Reporter(log=log), logs


def save_table(path: Path, headers, rows) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "数据"
    ws.append(list(headers))
    for row in rows:
        ws.append(list(row))
    wb.save(path)
    wb.close()
    return path


def inject_formula_caches(path: Path, values: dict[str, float]) -> None:
    """为 openpyxl 生成的公式补上缓存值，模拟 Excel 已计算并保存的文件。"""
    with zipfile.ZipFile(path, "r") as source:
        sheet_xml = source.read("xl/worksheets/sheet1.xml").decode("utf-8")
        for coordinate, value in values.items():
            pattern = rf'(<c r="{coordinate}"[^>]*>)(.*?)(</c>)'

            def replace_cache(match):
                body, count = re.subn(
                    r"<v\s*/>|<v>.*?</v>",
                    f"<v>{value}</v>",
                    match.group(2),
                    count=1,
                    flags=re.DOTALL,
                )
                if count != 1:
                    raise AssertionError(f"公式单元格 {coordinate} 缺少缓存值节点")
                return match.group(1) + body + match.group(3)

            sheet_xml, count = re.subn(
                pattern, replace_cache, sheet_xml, count=1, flags=re.DOTALL
            )
            if count != 1:
                raise AssertionError(f"未能为公式单元格 {coordinate} 写入测试缓存值")

        temp = path.with_name(path.stem + "_cached" + path.suffix)
        with zipfile.ZipFile(temp, "w") as target:
            for entry in source.infolist():
                data = sheet_xml.encode("utf-8") if entry.filename == "xl/worksheets/sheet1.xml" else source.read(entry.filename)
                target.writestr(entry, data)
    os.replace(temp, path)


def worksheet_values(path: Path, sheet_name: str, column: str):
    wb = load_workbook(path, data_only=False)
    try:
        ws = wb[sheet_name]
        return [cell.value for cell in ws[column][1:]]
    finally:
        wb.close()


class EdgeCaseTests(unittest.TestCase):
    def setUp(self) -> None:
        base = os.environ.get("PRISMSHEET_TEST_TMP", "").strip()
        if base:
            Path(base).mkdir(parents=True, exist_ok=True)
        self.root = Path(tempfile.mkdtemp(prefix="prismsheet_edge_", dir=base or None))

    def tearDown(self) -> None:
        for directory, _dirs, files in os.walk(self.root):
            for name in files:
                path = Path(directory) / name
                try:
                    path.chmod(stat.S_IREAD | stat.S_IWRITE)
                except OSError:
                    pass
        shutil.rmtree(self.root, ignore_errors=True)

    def test_identifier_text_roundtrip_in_both_engines(self) -> None:
        source = save_table(
            self.root / "identifiers.xlsx",
            ["编号", "分组", "数量"],
            [[IDENTIFIERS[0], "A", 1], [IDENTIFIERS[1], "A", 2], [IDENTIFIERS[2], "B", 3]],
        )
        wb = load_workbook(source)
        ws = wb.active
        for row in range(2, 5):
            ws.cell(row=row, column=1).number_format = "@"
        wb.save(source)
        wb.close()

        for keep_style in (False, True):
            engine = "fidelity" if keep_style else "fast"
            with self.subTest(operation="merge", engine=engine):
                output = self.root / f"merge_{engine}.xlsx"
                merge_files(
                    MergeOptions(
                        files=[str(source)],
                        output_path=str(output),
                        mode=MODE_SINGLE_SHEET,
                        keep_style=keep_style,
                    )
                )
                values = worksheet_values(output, "合并结果", "A")
                self.assertEqual(values, IDENTIFIERS)
                self.assertTrue(all(isinstance(value, str) for value in values))
                self.assertTrue(all(not value.endswith(".0") for value in values))

            with self.subTest(operation="split", engine=engine):
                output = self.root / f"split_{engine}.xlsx"
                split_file(
                    SplitOptions(
                        source_path=str(source),
                        sheet_name="数据",
                        split_column="分组",
                        mode=MODE_SHEETS,
                        keep_style=keep_style,
                        output_path=str(output),
                    )
                )
                self.assertEqual(worksheet_values(output, "A", "A"), IDENTIFIERS[:2])
                self.assertEqual(worksheet_values(output, "B", "A"), IDENTIFIERS[2:])

    def test_formula_cached_values_survive_merge_and_split(self) -> None:
        source = save_table(
            self.root / "formulas.xlsx",
            ["数值", "分组", "公式结果"],
            [[1, "A", None], [2, "A", None], [3, "B", None]],
        )
        wb = load_workbook(source)
        ws = wb.active
        ws["C2"] = "=SUM(A2:A4)"
        ws["C3"] = "=A3*2"
        ws["C4"] = "=A4*2"
        wb.save(source)
        wb.close()
        inject_formula_caches(source, {"C2": 6, "C3": 4, "C4": 6})

        for keep_style in (False, True):
            engine = "fidelity" if keep_style else "fast"
            with self.subTest(operation="merge", engine=engine):
                output = self.root / f"formula_merge_{engine}.xlsx"
                result = merge_files(
                    MergeOptions(
                        files=[str(source)],
                        output_path=str(output),
                        keep_style=keep_style,
                    )
                )
                wb = load_workbook(output, data_only=False)
                try:
                    values = [wb.active.cell(row=row, column=3).value for row in range(2, 5)]
                    types = [wb.active.cell(row=row, column=3).data_type for row in range(2, 5)]
                finally:
                    wb.close()
                self.assertEqual(values, [6, 4, 6])
                self.assertNotIn("f", types)
                self.assertTrue(all(value not in (None, "#REF!") for value in values))
                self.assertEqual(result.rows_written, 3)

            with self.subTest(operation="split", engine=engine):
                output = self.root / f"formula_split_{engine}.xlsx"
                split_file(
                    SplitOptions(
                        source_path=str(source),
                        sheet_name="数据",
                        split_column="分组",
                        mode=MODE_SHEETS,
                        keep_style=keep_style,
                        output_path=str(output),
                    )
                )
                self.assertEqual(worksheet_values(output, "A", "C"), [6, 4])
                self.assertEqual(worksheet_values(output, "B", "C"), [6])

    def test_merge_skips_blank_header_only_and_corrupt_xlsx(self) -> None:
        valid = save_table(self.root / "valid.xlsx", ["编号", "分组"], [["ok", "A"]])
        blank = self.root / "blank.xlsx"
        wb = Workbook()
        wb.save(blank)
        wb.close()
        header_only = save_table(self.root / "header_only.xlsx", ["编号", "分组"], [])
        zero = self.root / "zero.xlsx"
        zero.write_bytes(b"")
        corrupt = self.root / "corrupt.xlsx"
        corrupt.write_bytes(b"this is not an excel workbook")

        for keep_style in (False, True):
            for mode in (MODE_SINGLE_SHEET, MODE_MULTI_SHEET):
                engine = "fidelity" if keep_style else "fast"
                with self.subTest(engine=engine, mode=mode):
                    output = self.root / f"dirty_{engine}_{mode}.xlsx"
                    reporter, logs = make_reporter()
                    result = merge_files(
                        MergeOptions(
                            files=[str(blank), str(zero), str(valid), str(header_only), str(corrupt)],
                            output_path=str(output),
                            mode=mode,
                            keep_style=keep_style,
                        ),
                        reporter,
                    )
                    self.assertEqual(result.rows_written, 1)
                    self.assertEqual(result.files_processed, 1)
                    self.assertEqual(result.sheets_written, 1)
                    messages = "\n".join(message for _level, message in logs)
                    self.assertIn("zero.xlsx", messages)
                    self.assertIn("corrupt.xlsx", messages)
                    self.assertIn("blank.xlsx", messages)
                    self.assertIn("header_only.xlsx", messages)
                    self.assertTrue(any(level == "error" for level, _message in logs))
                    self.assertFalse(list(output.parent.glob(".prismsheet_out_*")))

    def test_split_rejects_blank_header_only_and_corrupt_source(self) -> None:
        blank = self.root / "split_blank.xlsx"
        wb = Workbook()
        wb.save(blank)
        wb.close()
        header_only = save_table(self.root / "split_header.xlsx", ["编号", "分组"], [])
        corrupt = self.root / "split_corrupt.xlsx"
        corrupt.write_bytes(b"")

        for source in (blank, header_only, corrupt):
            for keep_style in (False, True):
                with self.subTest(source=source.name, keep_style=keep_style):
                    with self.assertRaises(PrismSheetError):
                        split_file(
                            SplitOptions(
                                source_path=str(source),
                                split_column="分组",
                                mode=MODE_SHEETS,
                                keep_style=keep_style,
                                output_path=str(self.root / f"invalid_{source.stem}_{keep_style}.xlsx"),
                            )
                        )

    def test_long_sheet_name_conflicts_remain_unique_and_within_limit(self) -> None:
        prefix = "完全相同的工作表名称前缀_abcdefghijklmnopqrstuvwxyz"
        key_a = prefix + "_A"
        key_b = prefix + "_B"
        self.assertEqual(key_a[:31], key_b[:31])
        source = save_table(
            self.root / "long_sheet_source.xlsx",
            ["分组", "值"],
            [[key_a, 1], [key_b, 2]],
        )

        for keep_style in (False, True):
            with self.subTest(operation="split", keep_style=keep_style):
                output = self.root / f"long_split_{keep_style}.xlsx"
                result = split_file(
                    SplitOptions(
                        source_path=str(source),
                        sheet_name="数据",
                        split_column="分组",
                        mode=MODE_SHEETS,
                        keep_style=keep_style,
                        output_path=str(output),
                    )
                )
                wb = load_workbook(output, read_only=True)
                try:
                    names = wb.sheetnames
                finally:
                    wb.close()
                self.assertEqual(len(names), 2)
                self.assertEqual(len({name.casefold() for name in names}), 2)
                self.assertTrue(all(len(name) <= 31 for name in names))
                self.assertEqual(result.rows_total, 2)

        first = save_table(self.root / f"{prefix}_first.xlsx", ["值"], [[1]])
        second = save_table(self.root / f"{prefix}_second.xlsx", ["值"], [[2]])
        for keep_style in (False, True):
            with self.subTest(operation="merge", keep_style=keep_style):
                output = self.root / f"long_merge_{keep_style}.xlsx"
                result = merge_files(
                    MergeOptions(
                        files=[str(first), str(second)],
                        output_path=str(output),
                        mode=MODE_MULTI_SHEET,
                        keep_style=keep_style,
                    )
                )
                wb = load_workbook(output, read_only=True)
                try:
                    names = wb.sheetnames
                finally:
                    wb.close()
                self.assertEqual(len(names), 2)
                self.assertEqual(len({name.casefold() for name in names}), 2)
                self.assertTrue(all(len(name) <= 31 for name in names))
                self.assertEqual(result.rows_written, 2)

    def test_rename_cross_directory_and_readonly_files(self) -> None:
        first_dir = self.root / "first"
        second_dir = self.root / "second"
        first = save_table(first_dir / "same.xlsx", ["值"], [[1]])
        second = save_table(second_dir / "same.xlsx", ["值"], [[2]])
        plan = build_plan([str(first), str(second)], RenameRules(prefix="新_"))
        self.assertTrue(all(item.status == STATUS_OK for item in plan))
        result = execute_plan(plan)
        self.assertEqual(result.renamed, 2)
        self.assertTrue((first_dir / "新_same.xlsx").is_file())
        self.assertTrue((second_dir / "新_same.xlsx").is_file())

        readonly_dir = self.root / "readonly"
        readonly = save_table(readonly_dir / "read.xlsx", ["值"], [[3]])
        readonly.chmod(stat.S_IREAD)
        try:
            readonly_plan = build_plan([str(readonly)], RenameRules(prefix="完成_"))
            self.assertEqual(readonly_plan[0].status, STATUS_OK)
            readonly_result = execute_plan(readonly_plan)
            self.assertEqual(readonly_result.renamed, 1)
            self.assertTrue((readonly_dir / "完成_read.xlsx").is_file())
        finally:
            for path in readonly_dir.glob("*.xlsx"):
                path.chmod(stat.S_IREAD | stat.S_IWRITE)

        conflict_dir = self.root / "readonly_target"
        source = save_table(conflict_dir / "source.xlsx", ["值"], [[4]])
        target = save_table(conflict_dir / "新_source.xlsx", ["值"], [[99]])
        target.chmod(stat.S_IREAD)
        try:
            conflict_plan = build_plan([str(source)], RenameRules(prefix="新_"))
            self.assertEqual(conflict_plan[0].status, STATUS_CONFLICT)
            self.assertIn("已存在", conflict_plan[0].message)
            with self.assertRaises(PrismSheetError):
                execute_plan(conflict_plan)
            wb = load_workbook(target, read_only=True)
            try:
                self.assertEqual(wb.active["A2"].value, 99)
            finally:
                wb.close()
        finally:
            target.chmod(stat.S_IREAD | stat.S_IWRITE)


if __name__ == "__main__":
    unittest.main(verbosity=2)

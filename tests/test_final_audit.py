# -*- coding: utf-8 -*-
"""独立终审发现的边界回归：旧版 XLS、空行、长名称与来源列冲突。

运行：.venv\Scripts\python.exe tests\test_final_audit.py
仅使用项目运行时依赖与标准库 unittest。
"""

from __future__ import annotations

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

from core.common import (  # noqa: E402
    FILENAME_MAX, Reporter, TaskCancelled,
    PrismSheetError,
    sanitize_filename,
)
from core.excel_guard import (  # noqa: E402
    FORMULA_BLOCK_ALL, SplitCache, inspect_split_column, read_dataframe,
)
from core.renamer import build_undo_plan  # noqa: E402
from core.merger import MergeOptions, merge_files  # noqa: E402
from core.renamer import STATUS_ERROR, RenameRules, build_plan, execute_plan  # noqa: E402
from core.sheet_scan import scan_structure, scan_xls_structure  # noqa: E402
from core.splitter import MODE_FILES, MODE_SHEETS, SplitOptions, split_file  # noqa: E402


class FinalAuditTests(unittest.TestCase):
    def setUp(self) -> None:
        base = os.environ.get("PRISMSHEET_TEST_TMP", "").strip()
        if base:
            Path(base).mkdir(parents=True, exist_ok=True)
        self.root = Path(tempfile.mkdtemp(prefix="prismsheet_audit_", dir=base or None))

    def tearDown(self) -> None:
        shutil.rmtree(self.root, ignore_errors=True)

    def save_book(self, name: str, headers, rows) -> Path:
        path = self.root / name
        wb = Workbook()
        ws = wb.active
        ws.title = "数据"
        ws.append(list(headers))
        for row in rows:
            ws.append(list(row))
        wb.save(path)
        wb.close()
        return path

    def test_disjoint_columns_and_source(self):
        a = self.save_book("a.xlsx", ["部门", "金额"], [["甲", 2]])
        b = self.save_book("b.xlsx", ["金额", "备注"], [[4, "补录"]])
        c = self.save_book("c.xlsx", ["费用", "姓名"], [[5, "王"]])
        for style in (False, True):
            opts = MergeOptions([str(a), str(b), str(c)], str(self.root / "all.xlsx"),
                                keep_style=style, add_source_column=True)
            wb = load_workbook(merge_files(opts).output_path)
            self.assertEqual(list(wb.active.values), [
                ("部门", "金额", "来源文件名", "备注", "费用", "姓名"),
                ("甲", 2, "a", None, None, None),
                (None, 4, "b", "补录", None, None),
                (None, None, "c", None, 5, "王"),
            ])
            wb.close()
            opts.files.append(str(self.save_book("d.xlsx", ["来源文件名"], [["原值"]])))
            with self.assertRaisesRegex(PrismSheetError, "重名"):
                merge_files(opts)

    def test_round_half_away_from_zero(self):
        path = self.save_book("r.xlsx", ["值"], [
            ["=ROUND(25,-1)"], ["=ROUND(-25,-1)"], ["=ROUND(1.005,2)"],
            ["=ROUND(-1.005,2)"], ["=ROUND(51,-2)"], ["=ROUND(49,-2)"],
        ])
        for style in (False, True):
            result = merge_files(MergeOptions([str(path)], str(self.root / "out.xlsx"), keep_style=style))
            wb = load_workbook(result.output_path)
            self.assertEqual([c.value for c in wb.active["A"][1:]], [30, -30, 1.01, -1.01, 100, 0])
            wb.close()

    def test_preview_cache_merged_cells_and_invalidation(self):
        path = self.save_book("cache.xlsx", ["区域", "金额"], [["甲", "=1+1"], [None, 3]])
        wb = load_workbook(path)
        wb.active.merge_cells("A2:A3")
        wb.save(path)
        wb.close()
        cache = SplitCache()
        opts = SplitOptions(str(path), "数据", 1, "区域", output_dir=str(self.root / "out"), cache=cache)
        with (
            mock.patch("core.excel_guard.read_dataframe", wraps=read_dataframe) as read,
            mock.patch("core.excel_guard.scan_structure", wraps=scan_structure) as scan,
        ):
            preview = inspect_split_column(str(path), "数据", 1, "区域", cache=cache)
            self.assertEqual(preview.top_groups, [("甲", 2)])
            inspect_split_column(str(path), "数据", 1, "金额", cache=cache)
            self.assertEqual(split_file(opts).rows_by_group, {"甲": 2})
            self.assertEqual(read.call_count, 1)
            self.assertEqual(scan.call_count, 1)
            opts.formula_policy = FORMULA_BLOCK_ALL
            with self.assertRaisesRegex(PrismSheetError, "禁止含公式"):
                split_file(opts)
            inspect_split_column(str(path), "数据", 1, "金额", cache=cache)
            self.save_book("cache.xlsx", ["区域", "金额"], [["乙", 4]])
            self.assertEqual(split_file(opts).rows_by_group, {"乙": 1})

    def test_rename_replacement_is_blocked(self):
        path = self.root / "a.txt"
        path.write_bytes(b"first")
        plan = build_plan([str(path)], RenameRules(prefix="x"))
        execute_plan(plan)
        current = Path(plan[0].target_path)
        undo = build_undo_plan(plan)
        current.rename(self.root / "backup.txt")
        current.write_bytes(b"other")
        with self.assertRaisesRegex(PrismSheetError, "替换"):
            build_undo_plan(plan)
        with self.assertRaisesRegex(PrismSheetError, "替换"):
            execute_plan(undo)
        self.assertEqual(current.read_bytes(), b"other")
        self.assertFalse(path.exists())

    def test_cancel_split_keeps_only_preexisting_files(self):
        path = self.save_book("s.xlsx", ["区域"], [["甲"], ["乙"]])
        for style in (False, True):
            out = self.root / str(style)
            out.mkdir()
            existing = out / "乙.xlsx"
            existing.write_bytes(b"original")
            done = []
            reporter = Reporter(progress=lambda n, total: done.append(n), is_cancelled=lambda: bool(done))
            with self.assertRaises(TaskCancelled):
                split_file(SplitOptions(str(path), "数据", 1, "区域", keep_style=style,
                                        output_dir=str(out)), reporter)
            self.assertEqual(list(out.iterdir()), [existing])
            self.assertEqual(existing.read_bytes(), b"original")

    @mock.patch("xlrd.open_workbook")
    def test_xls_scan_enables_merged_cell_records(self, open_workbook) -> None:
        book = mock.Mock()
        book.sheet_names.return_value = ["数据"]
        sheet = book.sheet_by_name.return_value
        sheet.merged_cells = [(1, 3, 1, 2)]  # B2:B3，xlrd 行号上界为开区间
        sheet.nrows = 3
        sheet.row_types.return_value = [2]  # XL_CELL_NUMBER：非空
        open_workbook.return_value = book

        structure = scan_xls_structure("fake.xls", "数据")

        open_workbook.assert_called_once_with(
            "fake.xls", on_demand=True, formatting_info=True
        )
        self.assertEqual(structure.merged, [(2, 3, 2, 2)])
        self.assertEqual(structure.nonblank_rows, [1, 2, 3])
        book.release_resources.assert_called_once_with()
        book.sheet_by_name.assert_called_once_with("数据")

    def test_fast_split_inherits_merges_after_leading_blank_row(self) -> None:
        source = self.root / "leading_blank.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "数据"
        ws.append(["编号", "区域"])
        ws.append([None, None])  # 首条数据前的整行空值也必须保留并对齐
        ws.append(["S1", "浦东"])
        ws.append(["S2", None])
        ws.append(["S3", None])
        ws.merge_cells("B3:B4")
        wb.save(source)
        wb.close()

        for keep_style in (False, True):
            with self.subTest(keep_style=keep_style):
                result = split_file(
                    SplitOptions(
                        source_path=str(source),
                        sheet_name="数据",
                        split_column="区域",
                        mode=MODE_SHEETS,
                        keep_style=keep_style,
                        output_path=str(self.root / f"leading_{keep_style}.xlsx"),
                    )
                )
                self.assertEqual(result.rows_by_group, {"未分类": 2, "浦东": 2})
                self.assertEqual(result.inherited_rows, 1)
                self.assertEqual(result.rows_total, 4)

    def test_long_dotted_group_value_cannot_bypass_filename_limit(self) -> None:
        value = "编号." + "长" * 300
        self.assertLessEqual(len(sanitize_filename(value)), FILENAME_MAX)
        source = self.save_book("long_group.xlsx", ["编号", "分组"], [["S1", value]])

        for keep_style in (False, True):
            with self.subTest(keep_style=keep_style):
                result = split_file(
                    SplitOptions(
                        source_path=str(source),
                        sheet_name="数据",
                        split_column="分组",
                        mode=MODE_FILES,
                        keep_style=keep_style,
                        output_dir=str(self.root / f"long_{keep_style}"),
                    )
                )
                self.assertEqual(result.rows_total, 1)
                self.assertEqual(len(result.outputs), 1)
                self.assertTrue(os.path.isfile(result.outputs[0]))
                self.assertLessEqual(len(os.path.basename(result.outputs[0])), FILENAME_MAX + 5)
                self.assertLessEqual(len(os.path.abspath(result.outputs[0])), 259)

    def test_rename_rejects_trailing_dot_or_space_instead_of_fake_success(self) -> None:
        source = self.root / "plain"
        source.write_text("original", encoding="utf-8")

        for suffix in (".", " ", ". "):
            with self.subTest(suffix=suffix):
                plan = build_plan([str(source)], RenameRules(suffix=suffix))
                self.assertEqual(plan[0].status, STATUS_ERROR)
                self.assertIn("结尾", plan[0].message)
                result = execute_plan(plan)
                self.assertEqual(result.renamed, 0)
                self.assertTrue(source.is_file())
                self.assertEqual(source.read_text(encoding="utf-8"), "original")

    def test_source_column_collision_never_overwrites_or_duplicates(self) -> None:
        source = self.save_book(
            "source_collision.xlsx",
            ["单号", "来源文件名"],
            [["S1", "原始来源"]],
        )

        for keep_style in (False, True):
            with self.subTest(keep_style=keep_style):
                output = self.root / f"collision_{keep_style}.xlsx"
                with self.assertRaisesRegex(PrismSheetError, "重名") as caught:
                    merge_files(
                        MergeOptions(
                            files=[str(source)],
                            output_path=str(output),
                            keep_style=keep_style,
                            add_source_column=True,
                        )
                    )
                self.assertIn("来源文件名", str(caught.exception))
                self.assertFalse(output.exists())
                wb = load_workbook(source, read_only=True)
                try:
                    self.assertEqual(wb.active["B2"].value, "原始来源")
                finally:
                    wb.close()


if __name__ == "__main__":
    unittest.main(verbosity=2)

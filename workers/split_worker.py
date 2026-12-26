# -*- coding: utf-8 -*-
"""workers.split_worker —— 模块二的后台任务（含动态联动所需的扫描任务）。"""

from __future__ import annotations

from typing import List, Optional, Tuple

from core.common import EMPTY_KEY_LABEL, Reporter, normalize_header, read_header_row, read_sheet_names
from core.excel_guard import (
    FORMULA_EVALUATE_OR_BLOCK,
    SplitColumnPreview,
    SplitCache,
    detect_header_row,
    inspect_split_column,
)
from core.splitter import SplitOptions, SplitResult, split_file, scan_worksheets, SheetChoice

from .base import BaseWorker


class SheetScanWorker(BaseWorker):
    """读取工作簿中所有 Sheet 名，用于填充下拉框。"""

    def __init__(self, path: str, parent: Optional[object] = None) -> None:
        super().__init__(parent)
        self.path = path

    def work(self, reporter: Reporter) -> List[str]:
        reporter.info(f"正在读取工作表列表：{self.path}")
        names = read_sheet_names(self.path)
        reporter.info(f"共 {len(names)} 个工作表")
        return names


class WorksheetScanWorker(BaseWorker):
    """整表拆分的勾选列表。"""

    def __init__(self, path: str) -> None:
        super().__init__()
        self.path = path

    def work(self, reporter: Reporter) -> List[SheetChoice]:
        return scan_worksheets(self.path, reporter)


class ColumnScanWorker(BaseWorker):
    """读取指定 Sheet 的表头行，返回规范化后的列名列表。"""

    def __init__(
        self,
        path: str,
        sheet_name: str,
        header_row: int,
        parent: Optional[object] = None,
    ) -> None:
        super().__init__(parent)
        self.path = path
        self.sheet_name = sheet_name
        self.header_row = header_row

    def work(self, reporter: Reporter) -> List[str]:
        reporter.info(
            f"正在读取表头：Sheet「{self.sheet_name}」第 {self.header_row} 行"
        )
        raw = read_header_row(self.path, self.sheet_name, self.header_row)
        columns = normalize_header(raw)
        reporter.info(f"共 {len(columns)} 列")
        return columns


class HeaderDetectWorker(BaseWorker):
    """自动探测工作表的最佳表头行号及列名列表。"""

    def __init__(
        self,
        path: str,
        sheet_name: Optional[str] = None,
        parent: Optional[object] = None,
    ) -> None:
        super().__init__(parent)
        self.path = path
        self.sheet_name = sheet_name

    def work(self, reporter: Reporter) -> Tuple[int, List[str]]:
        reporter.info(f"正在智能识别表头行：{self.path}")
        row_num, columns = detect_header_row(self.path, self.sheet_name)
        reporter.info(f"识别到第 {row_num} 行为表头（共 {len(columns)} 列）")
        return row_num, columns


class SplitPreviewWorker(BaseWorker):
    """轻量预览拆分列的分组分布与潜在公式告警。"""

    def __init__(
        self,
        path: str,
        sheet_name: str,
        header_row: int,
        split_column: str,
        empty_label: str = EMPTY_KEY_LABEL,
        formula_policy: str = FORMULA_EVALUATE_OR_BLOCK,
        cache: Optional[SplitCache] = None,
        parent: Optional[object] = None,
    ) -> None:
        super().__init__(parent)
        self.path = path
        self.sheet_name = sheet_name
        self.header_row = header_row
        self.split_column = split_column
        self.empty_label = empty_label
        self.formula_policy = formula_policy
        self.cache = cache

    def work(self, reporter: Reporter) -> SplitColumnPreview:
        return inspect_split_column(
            self.path,
            self.sheet_name,
            self.header_row,
            self.split_column,
            empty_label=self.empty_label,
            formula_policy=self.formula_policy,
            cache=self.cache,
        )


class SplitWorker(BaseWorker):
    """执行拆分。"""

    def __init__(self, options: SplitOptions, parent: Optional[object] = None) -> None:
        super().__init__(parent)
        self.options = options

    def work(self, reporter: Reporter) -> SplitResult:
        return split_file(self.options, reporter)

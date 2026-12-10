# -*- coding: utf-8 -*-
"""workers.split_worker —— 模块二的后台任务（含动态联动所需的扫描任务）。"""

from __future__ import annotations

from typing import List, Optional

from core.common import Reporter, normalize_header, read_header_row, read_sheet_names
from core.splitter import SplitOptions, SplitResult, split_file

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


class SplitWorker(BaseWorker):
    """执行按列拆分。"""

    def __init__(self, options: SplitOptions, parent: Optional[object] = None) -> None:
        super().__init__(parent)
        self.options = options

    def work(self, reporter: Reporter) -> SplitResult:
        return split_file(self.options, reporter)

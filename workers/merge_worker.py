# -*- coding: utf-8 -*-
"""workers.merge_worker —— 模块一的后台任务。"""

from __future__ import annotations

from typing import List, Optional, Tuple

from core.common import ExcelFileError, Reporter, read_sheet_names
from core.excel_guard import detect_header_row
from core.merger import MergeOptions, MergeResult, merge_files

from .base import BaseWorker


class MergeHeaderDetectWorker(BaseWorker):
    """读取首份待合并文件的指定工作表并自动识别表头行。"""

    def __init__(
        self,
        path: str,
        sheet_index: int = 0,
        parent: Optional[object] = None,
    ) -> None:
        super().__init__(parent)
        self.path = path
        self.sheet_index = sheet_index

    def work(self, reporter: Reporter) -> Tuple[int, List[str]]:
        names = read_sheet_names(self.path)
        if not names:
            raise ExcelFileError("工作簿中没有任何工作表")
        if not 0 <= self.sheet_index < len(names):
            raise ExcelFileError(
                f"工作表序号 {self.sheet_index + 1} 超出范围（共 {len(names)} 个）"
            )
        target = names[self.sheet_index]
        reporter.info(f"正在自动识别表头行：{target}")
        row_num, columns = detect_header_row(self.path, target)
        reporter.info(f"识别到第 {row_num} 行为表头（共 {len(columns)} 列）")
        return row_num, columns


class MergeWorker(BaseWorker):
    """执行多表合并。参数在主线程构造，业务在子线程运行。"""

    def __init__(self, options: MergeOptions, parent: Optional[object] = None) -> None:
        super().__init__(parent)
        self.options = options

    def work(self, reporter: Reporter) -> MergeResult:
        return merge_files(self.options, reporter)

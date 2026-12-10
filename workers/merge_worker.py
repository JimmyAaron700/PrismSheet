# -*- coding: utf-8 -*-
"""workers.merge_worker —— 模块一的后台任务。"""

from __future__ import annotations

from typing import Optional

from core.common import Reporter
from core.merger import MergeOptions, MergeResult, merge_files

from .base import BaseWorker


class MergeWorker(BaseWorker):
    """执行多表合并。参数在主线程构造，业务在子线程运行。"""

    def __init__(self, options: MergeOptions, parent: Optional[object] = None) -> None:
        super().__init__(parent)
        self.options = options

    def work(self, reporter: Reporter) -> MergeResult:
        return merge_files(self.options, reporter)

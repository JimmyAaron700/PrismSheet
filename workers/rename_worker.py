# -*- coding: utf-8 -*-
"""workers.rename_worker —— 模块三的后台任务。"""

from __future__ import annotations

from typing import List, Optional

from core.common import Reporter
from core.renamer import (
    RenamePlanItem,
    RenameResult,
    RenameRules,
    build_plan,
    execute_plan,
)

from .base import BaseWorker


class RenamePreviewWorker(BaseWorker):
    """生成重命名预览计划（只读磁盘，不改名）。"""

    def __init__(
        self,
        files: List[str],
        rules: RenameRules,
        parent: Optional[object] = None,
    ) -> None:
        super().__init__(parent)
        self.files = files
        self.rules = rules

    def work(self, reporter: Reporter) -> List[RenamePlanItem]:
        reporter.info(f"正在生成预览：{len(self.files)} 个文件")
        return build_plan(self.files, self.rules, reporter)


class RenameExecuteWorker(BaseWorker):
    """执行重命名。计划已在主线程确认过冲突状态。"""

    def __init__(self, items: List[RenamePlanItem], parent: Optional[object] = None) -> None:
        super().__init__(parent)
        self.items = items

    def work(self, reporter: Reporter) -> RenameResult:
        reporter.info("开始执行重命名（两阶段 + 失败回滚）")
        return execute_plan(self.items, reporter)

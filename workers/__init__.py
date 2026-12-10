# -*- coding: utf-8 -*-
"""workers 包 —— 基于 QThread 的后台任务层。

分层约定：
* ``signals.py``  只定义信号，不含逻辑；
* ``base.py``     模板方法：统一处理日志/进度/异常/取消，子类只实现 ``work()``；
* ``*_worker.py`` 各功能模块的具体任务，只做"参数搬运 + 调用 core"；
* ``runner.py``   任务调度器：负责禁用按钮、接通信号到日志面板、生命周期管理。

铁律：**子线程内绝不触碰任何 QWidget**，一切 UI 更新都通过信号回到主线程。
"""

from .base import BaseWorker
from .runner import TaskRunner
from .signals import WorkerSignals
from .merge_worker import MergeWorker
from .split_worker import ColumnScanWorker, SheetScanWorker, SplitWorker
from .rename_worker import RenameExecuteWorker, RenamePreviewWorker

__all__ = [
    "BaseWorker",
    "TaskRunner",
    "WorkerSignals",
    "MergeWorker",
    "SheetScanWorker",
    "ColumnScanWorker",
    "SplitWorker",
    "RenamePreviewWorker",
    "RenameExecuteWorker",
]

# -*- coding: utf-8 -*-
"""workers.signals —— 后台线程与主线程之间的唯一通信契约。

信号全部定义在 ``QObject`` 子类上，由 ``BaseWorker`` 在**主线程**构造，
因此子线程里 ``emit`` 时 Qt 会自动做跨线程排队（QueuedConnection），
槽函数一定在主线程执行，UI 控件可以安全更新。
"""

from __future__ import annotations

from PySide6.QtCore import QObject, Signal


class WorkerSignals(QObject):
    """后台任务的信号集合。

    :ivar log: ``(message, level)``，level 取 info / warn / error / success
    :ivar progress: ``(current, total)``，用于驱动底部进度条
    :ivar succeeded: 任务成功，携带业务结果对象（MergeResult 等）
    :ivar failed: 任务失败，携带**已翻译成中文**的错误信息
    :ivar cancelled: 用户主动取消
    """

    log = Signal(str, str)
    progress = Signal(int, int)
    succeeded = Signal(object)
    failed = Signal(str)
    cancelled = Signal()

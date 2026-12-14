# -*- coding: utf-8 -*-
"""workers.runner —— 任务调度器。

职责：
* 同一时刻只允许一个主任务在跑（重复点击直接忽略并提示）；
* 把 worker 的信号接到日志面板（duck typing，workers 层不 import ui）；
* 通过 ``busyChanged`` 通知主窗口禁用/恢复操作按钮；
* 持有 worker 引用，防止 QThread 被 Python GC 提前回收导致信号丢失；
* 支持**接力启动**（``chain=True``）：上一个任务的成功回调里立刻启动下一个任务，
  拆分页的"读 Sheet → 读列名"联动就靠它，不会被忙碌检查挡住；
* 线程对象只在**确认结束后**才销毁，杜绝
  ``QThread: Destroyed while thread is still running`` 导致的进程异常退出。

实现要点（踩坑记录）：
1. 每个任务的信号都用 ``functools.partial`` 绑定到该任务自身，
   不依赖 ``QObject.sender()``（PySide6 跨线程场景下可能返回 None）；
2. **以结果信号为准判定任务结束**：PySide6 不保证 ``succeeded`` 先于
   ``QThread.finished`` 投递（Python 回调可能更晚），因此不能用 ``finished``
   判定"任务完成"，否则会出现"按钮已恢复但结果还没回填"的窗口；
   ``finished`` 只作为兜底（延时确认结果信号是否丢失）；
3. ``_finalize`` 幂等：无论结果信号与兜底定时器谁先到、是否重复到达，
   任务都只会被收尾一次，按钮**必然**恢复；
4. ``manages_progress=False`` 的调度器（拆分页的扫描任务）不碰进度条、不发忙碌信号，
   避免与主任务互相干扰。
"""

from __future__ import annotations

import traceback
from dataclasses import dataclass
from functools import partial
from typing import Callable, List, Optional

from PySide6.QtCore import QObject, QTimer, Signal

from .base import BaseWorker

#: 结果信号迟迟不到时，兜底收尾的等待时间（毫秒）
_FALLBACK_MS = 800
#: 已结束但暂不销毁的线程数量上限（保证迟到信号仍能投递）
_RETIRE_LIMIT = 8


@dataclass
class _Task:
    worker: Optional[BaseWorker]
    on_success: Optional[Callable[[object], None]] = None
    on_failed: Optional[Callable[[str], None]] = None
    on_cancelled: Optional[Callable[[], None]] = None
    done: bool = False
    finalized: bool = False


class TaskRunner(QObject):
    """后台任务调度器。

    :param manages_progress: 是否由本调度器驱动进度条与 ``busyChanged``。
        辅助性的扫描任务应设为 ``False``，这样它们结束时不会把正在运行的主任务
        进度条重置为"就绪"，也不会误触发界面的忙碌/恢复。
    """

    #: 任务开始/结束，UI 层据此禁用或恢复按钮
    busyChanged = Signal(bool)

    def __init__(
        self,
        log_panel,
        parent: Optional[QObject] = None,
        manages_progress: bool = True,
    ) -> None:
        super().__init__(parent)
        self._log_panel = log_panel
        self._manages_progress = bool(manages_progress)
        self._tasks: List[_Task] = []
        self._retired: List[_Task] = []
        #: 线程尚未完全退出、需等 ``finished`` 后再销毁的任务（必须保持引用，防止被 GC）
        self._pending_release: List[_Task] = []

    # ------------------------------------------------------------------
    @property
    def busy(self) -> bool:
        """只要还有任务没交付结果，就视为忙碌。"""
        return bool(self._tasks)

    @property
    def log_panel(self):
        """日志面板（只供主线程写日志，不暴露给子线程）。"""
        return self._log_panel

    def log(self, message: str, level: str = "info") -> None:
        self._log_panel.append(message, level)

    # ------------------------------------------------------------------
    def start(
        self,
        worker: BaseWorker,
        on_success: Optional[Callable[[object], None]] = None,
        on_failed: Optional[Callable[[str], None]] = None,
        on_cancelled: Optional[Callable[[], None]] = None,
        chain: bool = False,
    ) -> bool:
        """启动任务。

        :param chain: 允许在"上一个任务的结果回调"里接力启动（联动扫描场景）。
        :return: 成功启动返回 ``True``；已有任务未交付结果且未声明接力时返回 ``False``。
        """
        if self.busy and not chain:
            self._log_panel.append("已有任务正在执行，请等待完成或点击「中止任务」", "warn")
            return False

        task = _Task(worker, on_success, on_failed, on_cancelled)
        self._tasks.append(task)

        # 每个任务用独立的 partial 绑定，回调不会串台。
        # 接线/启动任何一步失败都必须回滚：否则任务会永远留在 _tasks 里，按钮再也恢复不了。
        try:
            worker.signals.log.connect(partial(self._on_log, task))
            worker.signals.progress.connect(partial(self._on_progress, task))
            worker.signals.succeeded.connect(partial(self._on_succeeded, task))
            worker.signals.failed.connect(partial(self._on_failed, task))
            worker.signals.cancelled.connect(partial(self._on_cancelled, task))
            worker.finished.connect(partial(self._on_thread_finished, task))

            if self._manages_progress:
                if not chain:
                    self._log_panel.reset_progress()
                self.busyChanged.emit(True)
            worker.start()
        except Exception:  # noqa: BLE001
            self._log_panel.append(f"任务启动失败，请重试：\n{traceback.format_exc()}", "error")
            self._finalize(task)
            return False
        return True

    def cancel(self) -> None:
        """请求取消当前所有任务（协作式，任务会在下一个检查点退出）。"""
        running = [t.worker for t in self._tasks if t.worker is not None and not t.worker.isFinished()]
        if running:
            self._log_panel.append("正在中止任务…", "warn")
            for worker in running:
                worker.request_cancel()

    def wait(self, msecs: int = 5000) -> bool:
        """等待所有仍在运行的线程结束（窗口关闭时使用）。"""
        ok = True
        seen = set()
        for task in self._tasks + self._retired + self._pending_release:
            worker = task.worker
            if worker is None or id(worker) in seen:
                continue
            seen.add(id(worker))
            if worker.isRunning():
                ok = worker.wait(msecs) and ok
        return ok

    def shutdown(self, msecs: int = 5000, quiet: bool = False) -> bool:
        """取消并等待所有任务退出；返回是否全部安全退出。

        ``quiet=True``（辅助扫描任务）时不写"正在取消"日志。

        **必须在窗口销毁前调用**：只要还有一个 QThread 在运行就退出，
        进程就会被 Qt 以 ``QThread: Destroyed while thread is still running`` 中止。
        """
        if not self.busy and not self.any_running():
            return True
        if quiet:
            for task in self._tasks + self._retired + self._pending_release:
                if task.worker is not None:
                    task.worker.request_cancel()
        else:
            self.cancel()
        return self.wait(msecs)

    def release_finished(self) -> None:
        """窗口关闭时丢弃已结束任务的排队回调，避免访问即将销毁的控件。"""
        # wait() 只等线程结束，Qt 主线程仍可能尚未收到结果及日志信号。
        for task in list(self._tasks):
            if task.worker is not None and task.worker.isFinished():
                task.done = task.finalized = True
                task.on_success = task.on_failed = task.on_cancelled = None
                self._tasks.remove(task)
                self._retire(task)
        while self._retired:
            self._retire(self._retired.pop(0))

    def any_running(self) -> bool:
        """是否还有**线程仍在运行**（与 :attr:`busy` 不同：不依赖结果信号是否已送达）。"""
        return any(
            task.worker is not None and task.worker.isRunning()
            for task in self._tasks + self._retired + self._pending_release
        )

    # ------------------------------------------------------------------
    # 槽函数（均由主线程事件循环调用）
    # ------------------------------------------------------------------
    def _on_log(self, task: _Task, message: str, level: str) -> None:
        if task.finalized:
            return
        self._log_panel.append(message, level)

    def _on_progress(self, task: _Task, current: int, total: int) -> None:
        if task.finalized:
            return
        if self._manages_progress:
            self._log_panel.set_progress(current, total)

    def _on_succeeded(self, task: _Task, result: object) -> None:
        if task.finalized:
            return
        task.done = True
        self._invoke(task.on_success, result)
        self._finalize(task)

    def _on_failed(self, task: _Task, message: str) -> None:
        if task.finalized:
            return
        task.done = True
        self._invoke(task.on_failed, message)
        self._finalize(task)

    def _on_cancelled(self, task: _Task) -> None:
        if task.finalized:
            return
        task.done = True
        self._invoke(task.on_cancelled)
        self._finalize(task)

    def _on_thread_finished(self, task: _Task) -> None:
        """线程已结束。此时结果信号可能仍在排队，延时兜底确认。"""
        if task.done:
            return
        QTimer.singleShot(_FALLBACK_MS, partial(self._finalize_if_pending, task))

    # ------------------------------------------------------------------
    def _invoke(self, callback: Optional[Callable], *args) -> None:
        """安全调用 UI 回调：异常不让任务卡死在"忙碌"状态。"""
        if callback is None:
            return
        try:
            callback(*args)
        except Exception:  # noqa: BLE001
            self._log_panel.append(
                f"界面回调异常：\n{traceback.format_exc()}", "error"
            )

    def _finalize_if_pending(self, task: _Task) -> None:
        if task.done or task not in self._tasks:
            return
        self._log_panel.append("任务结果信号未到达，已强制收尾", "warn")
        task.done = True
        self._finalize(task)

    def _finalize(self, task: _Task) -> None:
        """收尾一个任务（幂等）：移出运行队列、延迟销毁线程、恢复界面。"""
        if task.finalized:
            return
        task.finalized = True

        if task in self._tasks:
            self._tasks.remove(task)

        # 延迟销毁线程对象，保证迟到信号仍能投递
        self._retired.append(task)
        while len(self._retired) > _RETIRE_LIMIT:
            self._retire(self._retired.pop(0))

        if not self._manages_progress:
            return
        if self._tasks:
            self.busyChanged.emit(True)   # 仍有接力任务在跑
        else:
            self._log_panel.set_progress(0, 0)
            self.busyChanged.emit(False)

    def _retire(self, task: _Task) -> None:
        """彻底释放一个已结束的任务。

        只有确认线程**已经退出**才 ``deleteLater``；万一仍在收尾，
        就保持引用并等 ``finished`` 信号到了再销毁（Qt 官方推荐做法），
        绝不在运行中销毁 QThread，也绝不让运行中的线程对象被垃圾回收。
        """
        worker = task.worker
        if worker is None:
            return
        if worker.isFinished():
            task.worker = None
            worker.deleteLater()
            return
        self._pending_release.append(task)
        try:
            worker.finished.connect(partial(self._release_pending, task))
        except (RuntimeError, TypeError):
            pass

    def _release_pending(self, task: _Task) -> None:
        """``finished`` 已到：现在可以安全销毁线程对象。"""
        worker, task.worker = task.worker, None
        if task in self._pending_release:
            self._pending_release.remove(task)
        if worker is not None:
            worker.deleteLater()

# -*- coding: utf-8 -*-
"""workers.base —— 后台任务模板基类。

子类只需实现 :meth:`BaseWorker.work`，其余全部由基类兜住：

* 把 core 层的 ``Reporter`` 回调转成 Qt 信号（跨线程安全）；
* 统一异常翻译：``PermissionError`` → "文件正被 Excel/WPS 占用"；
* 支持协作式取消：core 层在循环里调用 ``reporter.check_cancel()``。
"""

from __future__ import annotations

import traceback
from typing import Any, Optional

from PySide6.QtCore import QThread

from core.common import PrismSheetError, Reporter, TaskCancelled

from .signals import WorkerSignals


class BaseWorker(QThread):
    """所有后台任务的基类。

    生命周期：``runner.start(worker)`` → ``run()``（子线程）→ 信号 → ``finished``。
    """

    def __init__(self, parent: Optional[object] = None) -> None:
        super().__init__(parent)
        # 信号对象必须在主线程构造，才能保证跨线程排队投递
        self.signals = WorkerSignals()
        self._cancel_requested = False
        self._reporter = Reporter(
            log=self.signals.log.emit,
            progress=self.signals.progress.emit,
            is_cancelled=lambda: self._cancel_requested or self.isInterruptionRequested(),
        )

    # ------------------------------------------------------------------
    # 供 UI 调用
    # ------------------------------------------------------------------
    def request_cancel(self) -> None:
        """请求取消。core 层会在下一个检查点抛出 TaskCancelled 安全退出。"""
        self._cancel_requested = True
        self.requestInterruption()

    @property
    def reporter(self) -> Reporter:
        return self._reporter

    # ------------------------------------------------------------------
    # 子类实现
    # ------------------------------------------------------------------
    def work(self, reporter: Reporter) -> Any:
        """实际业务逻辑，**运行在子线程**。禁止在此处操作任何 QWidget。"""
        raise NotImplementedError

    # ------------------------------------------------------------------
    # QThread 入口
    # ------------------------------------------------------------------
    def run(self) -> None:  # noqa: D102
        """线程入口：无论 ``work()`` 以何种方式结束，都保证发出**恰好一个**终止信号。

        ``succeeded`` / ``failed`` / ``cancelled`` 三者必发其一（且只发其一），
        调度器据此恢复按钮；即使 ``work()`` 抛出预料之外的异常，
        界面也不会卡在忙碌态。
        """
        try:
            self._reporter.check_cancel()
            result = self.work(self._reporter)
            self.signals.succeeded.emit(result)
        except TaskCancelled:
            self.signals.log.emit("任务已取消", "warn")
            self.signals.cancelled.emit()
        except PrismSheetError as exc:
            message = str(exc)
            self.signals.log.emit(f"任务失败：{message}", "error")
            self.signals.failed.emit(message)
        except PermissionError as exc:
            from core.common import LOCKED_HINT

            message = f"{LOCKED_HINT}：{exc.filename or ''}"
            self.signals.log.emit(f"任务失败：{message}", "error")
            self.signals.failed.emit(message)
        except Exception as exc:  # noqa: BLE001 — 兜底：不让子线程静默崩溃
            message = f"{type(exc).__name__}: {exc}"
            self.signals.log.emit(
                f"任务失败：{message}\n{traceback.format_exc()}", "error"
            )
            self.signals.failed.emit(message)

"""工作区页面的公共布局、日志及后台扫描生命周期。"""

from __future__ import annotations

from PySide6.QtWidgets import QVBoxLayout, QWidget

from workers.runner import TaskRunner
from .widgets import BentoGrid, make_scroll_area


class WorkspacePage(QWidget):
    """所有页面共享主任务调度器。需要后台探测时才创建独立扫描器。"""

    def __init__(self, runner: TaskRunner, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("WorkspacePage")
        self.runner = runner
        self._busy = False
        self._scan_runner: TaskRunner | None = None
        self.bento_grid = BentoGrid(self)

    def _mount_grid(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 2, 0, 0)
        layout.addWidget(make_scroll_area(self, self.bento_grid), 1)

    def _log(self, message: str, level: str = "info") -> None:
        self.runner.log(message, level)

    @property
    def scan_runner(self) -> TaskRunner:
        if self._scan_runner is None:
            self._scan_runner = TaskRunner(self.runner.log_panel, self, manages_progress=False)
        return self._scan_runner

    def shutdown_scans(self, msecs: int = 3000) -> bool:
        if self._scan_runner is None:
            return True
        ok = self._scan_runner.shutdown(msecs, quiet=True)
        if ok:
            self._scan_runner.release_finished()
        return ok

    def receive_paths(self, paths: list[str]) -> None:
        """有文件输入的页面将粘贴路径交给对应控件。"""

    def save_settings(self) -> None:
        """有持久化选项的页面在此保存。"""

    def set_busy(self, busy: bool) -> None:
        self._busy = busy
        self.setEnabled(not busy)

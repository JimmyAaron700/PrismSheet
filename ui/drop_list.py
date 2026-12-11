# -*- coding: utf-8 -*-
"""ui.drop_list —— 支持从 Windows 资源管理器拖拽的控件。

拖拽要点（PySide6 / Qt6）：
1. ``setAcceptDrops(True)`` 打开控件的拖放接收能力；
2. ``dragEnterEvent`` / ``dragMoveEvent`` 里判断 ``mimeData().hasUrls()``，
   只有"文件/文件夹"才 ``acceptProposedAction()``，否则拖进来会被拒绝；
3. ``dropEvent`` 中用 ``url.toLocalFile()`` 取出本地路径，
   再通过信号抛给业务层，控件本身不做任何过滤（文件夹展开由 core 负责）。
"""

from __future__ import annotations

from typing import List, Optional

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import (
    QDragEnterEvent,
    QDragMoveEvent,
    QDropEvent,
    QKeySequence,
    QPainter,
    QPalette,
    QPen,
)
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QFileDialog,
    QHBoxLayout,
    QLineEdit,
    QListWidget,
    QWidget,
)

from .motion import MaterialButton
from .settings import remember_input_directory, user_settings

#: 文件对话框使用的 Excel 过滤器（与 core.common.EXCEL_EXTS 保持一致）
EXCEL_FILE_FILTER = "Excel 文件 (*.xlsx *.xlsm *.xls *.xltx *.xltm);;所有文件 (*.*)"


def _extract_local_paths(event) -> List[str]:
    """从拖放事件中提取本地文件/文件夹路径。"""
    mime = event.mimeData()
    if not mime.hasUrls():
        return []
    paths = []
    for url in mime.urls():
        if url.isLocalFile():
            local = url.toLocalFile()
            if local:
                paths.append(local)
    return paths


def extract_clipboard_paths() -> List[str]:
    """从系统剪贴板提取本地文件或文件夹路径（支持文件复制与路径文本）。"""
    import os

    cb = QApplication.clipboard()
    if cb is None:
        return []
    mime = cb.mimeData()
    if mime is None:
        return []
    if mime.hasUrls():
        urls = [u.toLocalFile() for u in mime.urls() if u.isLocalFile() and u.toLocalFile()]
        if urls:
            return urls
    if mime.hasText():
        found: List[str] = []
        for raw_line in mime.text().splitlines():
            cand = raw_line.strip().strip('"').strip("'")
            if cand and os.path.exists(cand):
                found.append(cand)
        return found
    return []


class DropListWidget(QListWidget):
    """可拖入文件/文件夹的列表控件（支持 Delete 删除与 Ctrl+V 粘贴路径）。

    :ivar pathsDropped: 拖入或粘贴的**原始路径**（可能是文件夹），由外部决定如何展开
    """

    pathsDropped = Signal(list)
    deleteRequested = Signal()

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setAcceptDrops(True)
        # DropOnly：只接收外部拖入，不允许列表内部拖动排序
        self.setDragDropMode(QAbstractItemView.DropOnly)
        self.setDefaultDropAction(Qt.CopyAction)
        self.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.setAlternatingRowColors(False)
        self.setMinimumHeight(140)
        self._hint_text = "把 Excel 文件或整个文件夹拖到这里（支持 Ctrl+V 粘贴路径）"

    # ------------------------------------------------------------------
    def set_hint_text(self, text: str) -> None:
        self._hint_text = text
        self.viewport().update()

    def keyPressEvent(self, event) -> None:  # noqa: N802
        if event.key() in (Qt.Key_Delete, Qt.Key_Backspace):
            self.deleteRequested.emit()
            event.accept()
            return
        if event.matches(QKeySequence.Paste):
            paths = extract_clipboard_paths()
            if paths:
                self.pathsDropped.emit(paths)
                event.accept()
                return
        super().keyPressEvent(event)

    # ------------------------------------------------------------------
    # 拖拽事件
    # ------------------------------------------------------------------
    def dragEnterEvent(self, event: QDragEnterEvent) -> None:  # noqa: N802
        if event.mimeData().hasUrls():
            self._set_drag_active(True)
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event: QDragMoveEvent) -> None:  # noqa: N802
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragLeaveEvent(self, event) -> None:  # noqa: N802
        self._set_drag_active(False)
        super().dragLeaveEvent(event)

    def dropEvent(self, event: QDropEvent) -> None:  # noqa: N802
        self._set_drag_active(False)
        paths = _extract_local_paths(event)
        if not paths:
            event.ignore()
            return
        event.acceptProposedAction()
        self.pathsDropped.emit(paths)

    def _set_drag_active(self, active: bool) -> None:
        self.setProperty("dragActive", active)
        self.style().unpolish(self)
        self.style().polish(self)
        self.viewport().update()

    # ------------------------------------------------------------------
    # 空列表时的引导文案
    # ------------------------------------------------------------------
    def paintEvent(self, event) -> None:  # noqa: N802
        super().paintEvent(event)
        if self.count() > 0:
            return
        painter = QPainter(self.viewport())
        painter.setPen(QPen(self.palette().color(QPalette.PlaceholderText)))
        painter.drawText(
            self.viewport().rect().adjusted(24, 24, -24, -24),
            Qt.AlignCenter | Qt.TextWordWrap,
            self._hint_text,
        )
        painter.end()


class SingleFilePicker(QWidget):
    """单文件选择器：支持拖入 + 浏览按钮。

    拖入多个文件时只取第一个，并通过 ``rejectedPaths`` 提示调用方。
    """

    fileChanged = Signal(str)
    rejectedPaths = Signal(list)

    def __init__(
        self,
        caption: str = "选择 Excel 文件",
        file_filter: str = EXCEL_FILE_FILTER,
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(parent)
        self._caption = caption
        self._filter = file_filter

        self.line_edit = QLineEdit(self)
        self.line_edit.setReadOnly(True)
        self.line_edit.setPlaceholderText("拖入或浏览选择一个 Excel 文件（支持 Ctrl+V 粘贴）")

        self.browse_button = MaterialButton("浏览…", self)
        self.browse_button.setObjectName("TonalButton")
        self.browse_button.clicked.connect(self._on_browse)

        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(8)
        layout.addWidget(self.line_edit, 1)
        layout.addWidget(self.browse_button)

        self.setAcceptDrops(True)

    # ------------------------------------------------------------------
    @property
    def file_path(self) -> str:
        return self.line_edit.text().strip()

    def set_file(self, path: str, emit: bool = True) -> None:
        self.line_edit.setText(path or "")
        if path:
            remember_input_directory([path])
        if emit:
            self.fileChanged.emit(self.file_path)

    def clear_file(self, emit: bool = True) -> None:
        self.set_file("", emit=emit)

    def setEnabled(self, enabled: bool) -> None:  # noqa: N802
        super().setEnabled(enabled)
        self.line_edit.setEnabled(enabled)
        self.browse_button.setEnabled(enabled)

    # ------------------------------------------------------------------
    def _on_browse(self) -> None:
        start_dir = user_settings().value("dialogs/input_dir", "", type=str)
        path, _ = QFileDialog.getOpenFileName(self, self._caption, start_dir, self._filter)
        if path:
            self.set_file(path)

    # ------------------------------------------------------------------
    # 拖拽事件
    # ------------------------------------------------------------------
    def dragEnterEvent(self, event: QDragEnterEvent) -> None:  # noqa: N802
        if event.mimeData().hasUrls():
            self._set_drag_active(True)
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event: QDragMoveEvent) -> None:  # noqa: N802
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragLeaveEvent(self, event) -> None:  # noqa: N802
        self._set_drag_active(False)
        super().dragLeaveEvent(event)

    def dropEvent(self, event: QDropEvent) -> None:  # noqa: N802
        self._set_drag_active(False)
        paths = _extract_local_paths(event)
        if not paths:
            event.ignore()
            return
        event.acceptProposedAction()
        self.receive_paths(paths)

    def receive_paths(self, paths: List[str]) -> None:
        # 拖入或粘贴文件夹时，取其中第一个 Excel 文件
        from core.common import collect_files

        files = collect_files(paths, recursive=True, excel_only=True)
        if not files:
            self.rejectedPaths.emit(paths)
            return
        if len(files) > 1:
            self.rejectedPaths.emit(files[1:])
        self.set_file(files[0])

    def _set_drag_active(self, active: bool) -> None:
        for widget in (self, self.line_edit):
            widget.setProperty("dragActive", active)
            widget.style().unpolish(widget)
            widget.style().polish(widget)
            widget.update()

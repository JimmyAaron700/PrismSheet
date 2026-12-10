# -*- coding: utf-8 -*-
"""可复用 UI 组件：Bento 卡片、响应式网格、文件列表与运行日志。"""

from __future__ import annotations

import html
import os
import subprocess
import sys
from dataclasses import dataclass
from datetime import datetime
from typing import List, Optional, Union

from PySide6.QtCore import QSize, Qt, QUrl, Signal
from PySide6.QtGui import QColor, QDesktopServices
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QFileDialog,
    QFrame,
    QGraphicsDropShadowEffect,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLayout,
    QListWidgetItem,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QVBoxLayout,
    QWidget,
)

from core.common import collect_files

from .drop_list import EXCEL_FILE_FILTER, DropListWidget
from .settings import remember_input_directory, user_settings
from .theme import GREY_TEXT, RED

LEVEL_COLORS = {
    "info": "#1D1D21",
    "warn": "#9A5B00",
    "error": RED,
    "success": "#137333",
}
DARK_LEVEL_COLORS = {
    "info": "#F7F7F8",
    "warn": "#FFC174",
    "error": "#FF7185",
    "success": "#75D99B",
}


def open_output_location(path: str) -> None:
    """在系统文件管理器中打开目录；传入文件时定位并选中该文件。"""
    target = os.path.abspath(str(path))
    if os.path.isfile(target):
        if sys.platform == "win32":
            subprocess.Popen(["explorer.exe", f"/select,{os.path.normpath(target)}"], close_fds=True)
            return
        target = os.path.dirname(target)
    if not os.path.isdir(target):
        raise FileNotFoundError(f"输出位置不存在：{target}")
    if not QDesktopServices.openUrl(QUrl.fromLocalFile(target)):
        raise OSError(f"无法打开输出目录：{target}")


class BentoCard(QFrame):
    """带统一标题、正文与主题感知投影的卡片容器。

    业务页只向 ``body`` 填充参数控件，不在卡片内编写业务逻辑。标题右侧可放
    主操作或状态标签，避免每个页面重复实现操作栏。
    """

    def __init__(
        self,
        title: str = "",
        subtitle: str = "",
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(parent)
        self.setObjectName("BentoCard")
        self.setFrameShape(QFrame.NoFrame)

        root = QVBoxLayout(self)
        root.setContentsMargins(16, 14, 16, 14)
        root.setSpacing(10)
        self.root_layout = root

        self.header_layout = QHBoxLayout()
        self.header_layout.setSpacing(8)
        step, separator, heading = title.partition("  ")
        self.step_label = None
        if separator and len(step) == 2 and step.isdigit():
            self.step_label = QLabel(step, self)
            self.step_label.setObjectName("CardStep")
            self.step_label.setAlignment(Qt.AlignCenter)
            self.header_layout.addWidget(self.step_label, 0, Qt.AlignTop)
            title = heading
        titles = QVBoxLayout()
        titles.setSpacing(2)
        self.title_label = QLabel(title, self)
        self.title_label.setObjectName("CardTitle")
        titles.addWidget(self.title_label)
        self.subtitle_label = QLabel(subtitle, self)
        self.subtitle_label.setObjectName("CardSubtitle")
        self.subtitle_label.setWordWrap(True)
        self.subtitle_label.setVisible(bool(subtitle))
        titles.addWidget(self.subtitle_label)
        self.header_layout.addLayout(titles, 1)
        root.addLayout(self.header_layout)

        self.body = QVBoxLayout()
        self.body.setSpacing(9)
        root.addLayout(self.body, 1)

        self._shadow = QGraphicsDropShadowEffect(self)
        self.setGraphicsEffect(self._shadow)
        app = QApplication.instance()
        theme = app.property("prismTheme") if app is not None else "light"
        self.update_elevation(theme or "light")

    def sizeHint(self):  # noqa: N802
        # 列表和表格的默认首选高度偏保守；卡片以最小可用高度参与网格测量，
        # 多余空间仍由 Expanding 策略分配，避免无意义的页级滚动。
        return self.root_layout.minimumSize()

    def add_action(self, widget: QWidget) -> None:
        """在卡片标题右侧追加操作或状态控件。"""
        self.header_layout.addWidget(widget, 0, Qt.AlignVCenter)

    def set_subtitle(self, text: str) -> None:
        self.subtitle_label.setText(text)
        self.subtitle_label.setVisible(bool(text))

    def update_elevation(self, theme: str) -> None:
        """浅色使用柔和海拔阴影，高对比主题使用硬边偏移阴影。"""
        if theme == "constructivist":
            self._shadow.setBlurRadius(0)
            self._shadow.setOffset(4, 4)
            self._shadow.setColor(QColor(0, 0, 0, 150))
        else:
            self._shadow.setBlurRadius(24)
            self._shadow.setOffset(0, 4)
            self._shadow.setColor(QColor(30, 30, 40, 24))


@dataclass(frozen=True)
class BentoPlacement:
    widget: QWidget
    row: int
    column: int
    column_span: int = 1
    row_span: int = 1


class BentoGrid(QWidget):
    """确定性 12 列 Bento 网格，窄窗口按业务步骤重排为单列。

    不依赖 QGridLayout 的拉伸分配，而是显式计算每张卡片的坐标与最小高度；
    这样即使列表、表格或跨行卡片同时存在，也不会出现重叠与遮挡。
    """

    GAP = 12

    def __init__(self, parent: Optional[QWidget] = None, breakpoint: int = 960) -> None:
        super().__init__(parent)
        self.breakpoint = breakpoint
        self._placements: List[BentoPlacement] = []
        self._compact: Optional[bool] = None
        self._minimum_height = 0
        self._reflowing = False
        self.setObjectName("BentoGrid")

    @property
    def compact(self) -> bool:
        return bool(self._compact)

    def sizeHint(self):  # noqa: N802
        return QSize(max(640, self.width()), max(1, self._minimum_height))

    def minimumSizeHint(self):  # noqa: N802
        return QSize(0, self._minimum_height)

    def add_card(
        self,
        widget: QWidget,
        row: int,
        column: int,
        column_span: int = 1,
        row_span: int = 1,
    ) -> None:
        widget.setParent(self)
        self._placements.append(BentoPlacement(widget, row, column, column_span, row_span))
        widget.show()
        self._reflow()

    def refresh(self) -> None:
        """主题或字体变化后，重新计算卡片最小高度与滚动范围。"""
        self._reflow()

    def resizeEvent(self, event) -> None:  # noqa: N802
        super().resizeEvent(event)
        self._reflow()

    @staticmethod
    def _grow(heights: List[int], weights: List[int], extra: int) -> None:
        total_weight = sum(weights)
        if extra <= 0 or total_weight <= 0:
            return
        added = 0
        for index, weight in enumerate(weights):
            delta = extra * weight // total_weight
            heights[index] += delta
            added += delta
        if extra > added:
            last = max(index for index, weight in enumerate(weights) if weight > 0)
            heights[last] += extra - added

    def _reflow(self) -> None:
        if self._reflowing:
            return
        self._reflowing = True
        try:
            compact = self.width() < self.breakpoint
            self._compact = compact
            ordered = sorted(self._placements, key=lambda item: (item.row, item.column))
            for placement in ordered:
                height = max(0, placement.widget.minimumSizeHint().height())
                placement.widget.setMinimumHeight(height)

            if compact:
                heights = [placement.widget.minimumHeight() for placement in ordered]
                weights = [
                    1 if placement.widget.sizePolicy().verticalPolicy() == QSizePolicy.Expanding else 0
                    for placement in ordered
                ]
                self._minimum_height = sum(heights) + self.GAP * max(0, len(heights) - 1)
                self._grow(heights, weights, self.height() - self._minimum_height)
                y = 0
                for placement, height in zip(ordered, heights):
                    placement.widget.setGeometry(0, y, self.width(), height)
                    y += height + self.GAP
            else:
                row_count = max((p.row + p.row_span for p in ordered), default=0)
                heights = [0] * row_count
                weights = [0] * row_count
                for placement in ordered:
                    if placement.row_span == 1:
                        heights[placement.row] = max(heights[placement.row], placement.widget.minimumHeight())
                    if placement.widget.sizePolicy().verticalPolicy() == QSizePolicy.Expanding:
                        for row in range(placement.row, placement.row + placement.row_span):
                            weights[row] = 1
                for placement in ordered:
                    if placement.row_span <= 1:
                        continue
                    rows = range(placement.row, placement.row + placement.row_span)
                    available = sum(heights[row] for row in rows) + self.GAP * (placement.row_span - 1)
                    deficit = placement.widget.minimumHeight() - available
                    if deficit > 0:
                        heights[placement.row + placement.row_span - 1] += deficit
                self._minimum_height = sum(heights) + self.GAP * max(0, row_count - 1)
                self._grow(heights, weights, self.height() - self._minimum_height)

                column_width = (self.width() - self.GAP * 11) / 12
                row_y = []
                y = 0
                for height in heights:
                    row_y.append(y)
                    y += height + self.GAP
                for placement in ordered:
                    x = round(placement.column * (column_width + self.GAP))
                    width = round(column_width * placement.column_span + self.GAP * (placement.column_span - 1))
                    height = sum(heights[placement.row:placement.row + placement.row_span])
                    height += self.GAP * (placement.row_span - 1)
                    placement.widget.setGeometry(x, row_y[placement.row], width, height)
            self.updateGeometry()
        finally:
            self._reflowing = False

        parent = self.parentWidget()
        while parent is not None:
            if isinstance(parent, ResponsiveScrollArea):
                parent._sync_content_size()
                break
            parent = parent.parentWidget()


class ResponsiveScrollArea(QScrollArea):
    """按视口宽度驱动 BentoGrid，并以真实最小高度决定纵向滚动。"""

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setWidgetResizable(False)

    def set_content(self, content: QWidget) -> None:
        self.setWidget(content)
        self._sync_content_size()

    def showEvent(self, event) -> None:  # noqa: N802
        super().showEvent(event)
        content = self.widget()
        if content is not None and content.objectName() == "BentoGrid":
            content.refresh()  # 首次可见时 QSS 已完成抛光，需要重新测量中文字体与边框
        self._sync_content_size()

    def resizeEvent(self, event) -> None:  # noqa: N802
        super().resizeEvent(event)
        self._sync_content_size()

    def _sync_content_size(self) -> None:
        content = self.widget()
        if content is None:
            return
        width = max(0, self.viewport().width())
        # 第一次调整宽度会触发网格重排；随后重新读取单列/双列的最小高度。
        content.resize(width, max(self.viewport().height(), content.minimumSizeHint().height()))
        height = max(self.viewport().height(), content.minimumSizeHint().height())
        if content.width() != width or content.height() != height:
            content.resize(width, height)


def make_scroll_area(parent: QWidget, content: Union[QLayout, QWidget]) -> QScrollArea:
    """创建只纵向滚动的页面容器，保留控件最小尺寸并禁止横向裁切。"""
    if isinstance(content, QLayout):
        widget = QWidget(parent)
        widget.setLayout(content)
    else:
        widget = content
    widget.setObjectName("PageContent")
    if widget.layout() is not None:
        widget.layout().setSizeConstraint(QLayout.SetMinimumSize)

    scroll = ResponsiveScrollArea(parent)
    scroll.setObjectName("PageScroll")
    scroll.setFrameShape(QFrame.NoFrame)
    scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
    scroll.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
    # add_card 在控件尚未入滚动区时会先按列表/表格的较大 sizeHint 展开；
    # 挂载前复位到真实最小尺寸，避免 QScrollArea 把这次临时尺寸当成首选值。
    hint = widget.minimumSizeHint()
    if hint.isValid():
        widget.resize(hint)
    scroll.set_content(widget)
    return scroll


class LogPanel(BentoCard):
    """底部常驻任务状态、进度和只读日志；所有槽仅在主线程执行。"""

    cancelRequested = Signal()

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        self._entries = []
        super().__init__("运行日志", parent=parent)
        self.setFixedHeight(160)
        self.root_layout.setContentsMargins(14, 12, 14, 12)
        self.root_layout.setSpacing(8)
        self.body.setSpacing(8)

        self.state_label = QLabel("就绪", self)
        self.state_label.setObjectName("LogState")
        self.add_action(self.state_label)

        self.progress_bar = QProgressBar(self)
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        self.progress_bar.setFormat("就绪")

        self.cancel_button = QPushButton("中止任务", self)
        self.cancel_button.setObjectName("TonalButton")
        self.cancel_button.setEnabled(False)
        self.cancel_button.setMinimumWidth(104)
        self.cancel_button.clicked.connect(self._request_cancel)

        self.clear_button = QPushButton("清空日志", self)
        self.clear_button.setObjectName("QuietButton")
        self.clear_button.clicked.connect(self.clear_log)

        self.editor = QPlainTextEdit(self)
        self.editor.setObjectName("LogView")
        self.editor.setReadOnly(True)
        self.editor.setMaximumBlockCount(5000)
        self.editor.setMinimumHeight(54)

        self._controls_narrow = None
        self._top_controls = QGridLayout()
        self._top_controls.setSpacing(8)
        self._top_controls.setColumnStretch(0, 1)
        self._button_row = QHBoxLayout()
        self._button_row.setSpacing(8)
        self._button_row.addStretch(1)
        self._button_row.addWidget(self.cancel_button)
        self._button_row.addWidget(self.clear_button)
        self._top_controls.addWidget(self.progress_bar, 0, 0)
        self._top_controls.addLayout(self._button_row, 0, 1)
        self.body.addLayout(self._top_controls)
        self.body.addWidget(self.editor, 1)

    def resizeEvent(self, event) -> None:  # noqa: N802
        super().resizeEvent(event)
        narrow = self.width() < 640
        if narrow == self._controls_narrow:
            return
        self._controls_narrow = narrow
        self._top_controls.removeWidget(self.progress_bar)
        self._top_controls.removeItem(self._button_row)
        if narrow:
            self._top_controls.addWidget(self.progress_bar, 0, 0)
            self._top_controls.addLayout(self._button_row, 1, 0)
        else:
            self._top_controls.addWidget(self.progress_bar, 0, 0)
            self._top_controls.addLayout(self._button_row, 0, 1)
        self._top_controls.activate()
        self.setFixedHeight(200 if narrow else 160)

    def append(self, message: str, level: str = "info") -> None:
        """追加一行带时间戳的彩色日志。"""
        app = QApplication.instance()
        dark = bool(app and app.property("prismTheme") == "constructivist")
        stamp = datetime.now().strftime("%H:%M:%S")
        self._entries.append((stamp, str(message), level))
        if len(self._entries) > 5000:
            del self._entries[:-5000]
        self.editor.appendHtml(self._entry_html(stamp, str(message), level, dark))
        self.editor.verticalScrollBar().setValue(self.editor.verticalScrollBar().maximum())

    @staticmethod
    def _entry_html(stamp: str, message: str, level: str, dark: bool) -> str:
        palette = DARK_LEVEL_COLORS if dark else LEVEL_COLORS
        color = palette.get(level, palette["info"])
        stamp_color = "#A8A8B0" if dark else GREY_TEXT
        text = html.escape(message).replace("\n", "<br/>")
        return (
            f'<span style="color:{stamp_color}">[{stamp}]</span> '
            f'<span style="color:{color}">{text}</span>'
        )

    def update_elevation(self, theme: str) -> None:
        super().update_elevation(theme)
        if not hasattr(self, "editor"):
            return
        dark = theme == "constructivist"
        scrollbar = self.editor.verticalScrollBar()
        position = scrollbar.value()
        content = "".join(
            f"<div>{self._entry_html(stamp, message, level, dark)}</div>"
            for stamp, message, level in self._entries
        )
        self.editor.document().setHtml(content)
        scrollbar.setValue(position)

    def set_progress(self, current: int, total: int) -> None:
        if total <= 0:
            self.progress_bar.setRange(0, 100)
            self.progress_bar.setValue(0)
            self.progress_bar.setFormat("就绪")
            self.state_label.setText("就绪")
            return
        self.progress_bar.setRange(0, total)
        self.progress_bar.setValue(min(current, total))
        percent = int(current * 100 / total) if total else 0
        self.progress_bar.setFormat(f"{percent}%  ({current}/{total})")
        self.state_label.setText("处理中")

    def reset_progress(self) -> None:
        self.set_progress(0, 0)

    def clear_log(self) -> None:
        self._entries.clear()
        self.editor.clear()

    def _request_cancel(self) -> None:
        self.cancel_button.setEnabled(False)
        self.cancel_button.setText("正在中止…")
        self.state_label.setText("正在中止")
        self.cancelRequested.emit()

    def set_cancel_enabled(self, enabled: bool) -> None:
        self.cancel_button.setText("中止任务")
        self.cancel_button.setEnabled(enabled)
        self.state_label.setText("处理中" if enabled else "就绪")


class FileListPanel(BentoCard):
    """文件输入卡片：拖拽、选择、递归筛选、移除与计数。"""

    filesChanged = Signal(list)
    message = Signal(str, str)

    def __init__(
        self,
        title: str = "待处理文件",
        excel_only: bool = True,
        hint_text: str = "把 Excel 文件或整个文件夹拖到这里",
        subtitle: str = "",
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(title, subtitle, parent)
        self.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Expanding)
        self._excel_only = excel_only
        self._raw_paths: List[str] = []
        self._excluded: set = set()

        self.list_widget = DropListWidget(self)
        self.list_widget.setObjectName("DropList")
        self.list_widget.setMinimumHeight(132)
        self.list_widget.set_hint_text(hint_text)
        self.list_widget.pathsDropped.connect(self.add_paths)

        self.btn_files = QPushButton("选择文件", self)
        self.btn_folder = QPushButton("选择文件夹", self)
        self.btn_remove = QPushButton("移除选中", self)
        self.btn_clear = QPushButton("清空列表", self)
        self.btn_files.setObjectName("TonalButton")
        self.btn_folder.setObjectName("TonalButton")
        self.btn_remove.setObjectName("QuietButton")
        self.btn_clear.setObjectName("QuietButton")

        self.btn_files.clicked.connect(self._on_choose_files)
        self.btn_folder.clicked.connect(self._on_choose_folder)
        self.btn_remove.clicked.connect(self.remove_selected)
        self.btn_clear.clicked.connect(self.clear)

        self.recursive_check = QCheckBox("递归子文件夹", self)
        self.recursive_check.setChecked(True)
        self.recursive_check.toggled.connect(self._recollect)

        self.count_label = QLabel("共 0 个文件", self)
        self.count_label.setObjectName("MetaBadge")

        buttons = QHBoxLayout()
        buttons.setSpacing(6)
        buttons.addWidget(self.btn_files)
        buttons.addWidget(self.btn_folder)
        buttons.addWidget(self.btn_remove)
        buttons.addWidget(self.btn_clear)
        buttons.addStretch(1)

        options = QHBoxLayout()
        options.setSpacing(8)
        options.addStretch(1)
        options.addWidget(self.recursive_check)
        options.addWidget(self.count_label)

        self.body.addWidget(self.list_widget, 1)
        self.body.addLayout(buttons)
        self.body.addLayout(options)

    def files(self) -> List[str]:
        return [self.list_widget.item(i).data(Qt.UserRole) for i in range(self.list_widget.count())]

    def set_files(self, files: List[str]) -> None:
        self.list_widget.clear()
        self._raw_paths = [str(f) for f in files]
        self._excluded = set()
        for path in self._raw_paths:
            self._append_item(path)
        self._refresh_count()
        self.filesChanged.emit(self.files())

    def add_paths(self, paths: List[str]) -> None:
        if not paths:
            return
        raw = [str(p) for p in paths]
        remember_input_directory(raw)
        self._raw_paths.extend(raw)
        for path in raw:
            if os.path.isfile(path):
                self._excluded.discard(os.path.normcase(os.path.abspath(path)))

        found = collect_files(raw, recursive=self.recursive_check.isChecked(), excel_only=self._excel_only)
        existing = self.files()
        existing_keys = {os.path.normcase(os.path.abspath(p)) for p in existing}
        added = 0
        for path in found:
            key = os.path.normcase(os.path.abspath(path))
            if key in existing_keys or key in self._excluded:
                continue
            existing_keys.add(key)
            self._append_item(path)
            added += 1

        self._refresh_count()
        if added:
            self.message.emit(f"新增 {added} 个文件，当前共 {self.list_widget.count()} 个", "info")
        elif not found:
            hint = "（当前只接收 Excel：.xlsx / .xlsm / .xls）" if self._excel_only else ""
            self.message.emit(f"拖入或选择的内容中没有找到可处理的文件{hint}", "warn")
        else:
            self.message.emit("没有新增文件（这些文件已在列表中）", "info")
        self.filesChanged.emit(self.files())

    def remove_selected(self) -> None:
        rows = sorted((self.list_widget.row(item) for item in self.list_widget.selectedItems()), reverse=True)
        if not rows:
            self.message.emit("请先在列表中选中要移除的文件", "warn")
            return
        for row in rows:
            path = self.list_widget.item(row).data(Qt.UserRole)
            self.list_widget.takeItem(row)
            self._excluded.add(os.path.normcase(os.path.abspath(path)))
            if path in self._raw_paths:
                self._raw_paths.remove(path)
        self._refresh_count()
        self.filesChanged.emit(self.files())

    def clear(self) -> None:
        self.list_widget.clear()
        self._raw_paths.clear()
        self._excluded.clear()
        self._refresh_count()
        self.filesChanged.emit([])

    def set_excel_only(self, excel_only: bool) -> None:
        self._excel_only = excel_only
        self._recollect()

    def set_controls_enabled(self, enabled: bool) -> None:
        for widget in (
            self.list_widget,
            self.btn_files,
            self.btn_folder,
            self.btn_remove,
            self.btn_clear,
            self.recursive_check,
        ):
            widget.setEnabled(enabled)

    def _recollect(self) -> None:
        if not self._raw_paths:
            self._refresh_count()
            return
        files = collect_files(self._raw_paths, recursive=self.recursive_check.isChecked(), excel_only=self._excel_only)
        self.list_widget.clear()
        for path in files:
            if os.path.normcase(os.path.abspath(path)) in self._excluded:
                continue
            self._append_item(path)
        self._refresh_count()
        self.filesChanged.emit(self.files())

    def _append_item(self, path: str) -> None:
        item = QListWidgetItem(path)
        item.setData(Qt.UserRole, path)
        item.setToolTip(path)
        self.list_widget.addItem(item)

    def _refresh_count(self) -> None:
        self.count_label.setText(f"共 {self.list_widget.count()} 个文件")

    def _on_choose_files(self) -> None:
        file_filter = EXCEL_FILE_FILTER if self._excel_only else "所有文件 (*.*)"
        start_dir = user_settings().value("dialogs/input_dir", "", type=str)
        paths, _ = QFileDialog.getOpenFileNames(self, "选择文件", start_dir, file_filter)
        if paths:
            self.add_paths(paths)

    def _on_choose_folder(self) -> None:
        start_dir = user_settings().value("dialogs/input_dir", "", type=str)
        folder = QFileDialog.getExistingDirectory(self, "选择文件夹", start_dir)
        if folder:
            self.add_paths([folder])

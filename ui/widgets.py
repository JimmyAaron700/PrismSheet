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

from PySide6.QtCore import QEasingCurve, QPropertyAnimation, QSize, Qt, QUrl, Signal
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
    QLineEdit,
    QListWidgetItem,
    QMenu,
    QPlainTextEdit,
    QScrollArea,
    QSizePolicy,
    QVBoxLayout,
    QWidget,
)

from core.common import collect_files

from .drop_list import EXCEL_FILE_FILTER, DropListWidget
from .motion import (
    AnimatedProgressBar,
    CardElevationAnimator,
    MaterialButton,
    StatusPulseDot,
    motion_enabled,
)
from .settings import remember_input_directory, user_settings
from .theme import GREY_TEXT, RED

LEVEL_COLORS = {
    "info": "#181B24",
    "warn": "#9A5B00",
    "error": RED,
    "success": "#147D45",
}
DARK_LEVEL_COLORS = {
    "info": "#F4F6FA",
    "warn": "#FFC174",
    "error": "#FF758C",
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
    """带统一步骤徽章、标题、正文与动态海拔阴影的 M3 Bento 卡片容器。"""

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
        root.setContentsMargins(15, 10, 15, 10)
        root.setSpacing(6)
        self.root_layout = root

        self.header_layout = QHBoxLayout()
        self.header_layout.setSpacing(10)

        titles = QVBoxLayout()
        titles.setSpacing(2)
        title_row = QHBoxLayout()
        title_row.setContentsMargins(0, 0, 0, 0)
        title_row.setSpacing(8)

        step, separator, heading = title.partition("  ")
        self.step_label = None
        if separator and len(step) == 2 and step.isdigit():
            self.step_label = QLabel(step, self)
            self.step_label.setObjectName("CardStep")
            self.step_label.setAlignment(Qt.AlignCenter)
            title_row.addWidget(self.step_label, 0, Qt.AlignVCenter)
            title = heading

        self.title_label = QLabel(title, self)
        self.title_label.setObjectName("CardTitle")
        title_row.addWidget(self.title_label, 1, Qt.AlignVCenter)
        titles.addLayout(title_row)

        self.subtitle_label = QLabel(subtitle, self)
        self.subtitle_label.setObjectName("CardSubtitle")
        self.subtitle_label.setWordWrap(True)
        self.subtitle_label.setVisible(bool(subtitle))
        titles.addWidget(self.subtitle_label)

        self.header_layout.addLayout(titles, 1)
        root.addLayout(self.header_layout)

        self.body = QVBoxLayout()
        self.body.setSpacing(6)
        root.addLayout(self.body, 1)

        self._shadow = QGraphicsDropShadowEffect(self)
        self.setGraphicsEffect(self._shadow)
        self._elevation = CardElevationAnimator(self, self._shadow)
        app = QApplication.instance()
        theme = app.property("prismTheme") if app is not None else "light"
        self.update_elevation(theme or "light")

    def sizeHint(self):  # noqa: N802
        return self.root_layout.minimumSize()

    def add_action(self, widget: QWidget) -> None:
        """在卡片标题右侧追加操作或状态控件。"""
        self.header_layout.addWidget(widget, 0, Qt.AlignVCenter)

    def set_subtitle(self, text: str) -> None:
        self.subtitle_label.setText(text)
        self.subtitle_label.setVisible(bool(text))

    def update_elevation(self, theme: str) -> None:
        """根据当前主题同步静止/悬停海拔阴影。"""
        if hasattr(self, "_elevation"):
            self._elevation.sync_theme(theme)


@dataclass(frozen=True)
class BentoPlacement:
    widget: QWidget
    row: int
    column: int
    column_span: int = 1
    row_span: int = 1


class BentoGrid(QWidget):
    """确定性 12 列 Bento 网格，带四边阴影留白，窄窗口自动重排为单列。"""

    MARGIN = 8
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

    def minimum_height_for_width(self, width: int) -> int:
        """按目标宽度无副作用计算单列或 12 列模式下的真实最小高度。"""
        compact = width < self.breakpoint
        ordered = sorted(self._placements, key=lambda item: (item.row, item.column))
        if compact:
            heights = [max(0, p.widget.minimumSizeHint().height()) for p in ordered]
            return sum(heights) + self.GAP * max(0, len(heights) - 1) + self.MARGIN * 2
        row_count = max((p.row + p.row_span for p in ordered), default=0)
        heights = [0] * row_count
        for p in ordered:
            if p.row_span == 1:
                heights[p.row] = max(heights[p.row], max(0, p.widget.minimumSizeHint().height()))
        for p in ordered:
            if p.row_span <= 1:
                continue
            rows = range(p.row, p.row + p.row_span)
            available = sum(heights[r] for r in rows) + self.GAP * (p.row_span - 1)
            deficit = max(0, p.widget.minimumSizeHint().height()) - available
            if deficit > 0:
                heights[p.row + p.row_span - 1] += deficit
        return sum(heights) + self.GAP * max(0, row_count - 1) + self.MARGIN * 2

    def refresh(self) -> None:
        """主题或字体变化后，重新计算卡片最小高度与滚动范围。"""
        self._reflow()
        parent = self.parentWidget()
        while parent is not None:
            if isinstance(parent, ResponsiveScrollArea):
                parent._sync_content_size()
                break
            parent = parent.parentWidget()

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

            avail_w = max(0, self.width() - self.MARGIN * 2)
            if compact:
                heights = [placement.widget.minimumHeight() for placement in ordered]
                weights = [
                    1 if placement.widget.sizePolicy().verticalPolicy() == QSizePolicy.Expanding else 0
                    for placement in ordered
                ]
                self._minimum_height = (
                    sum(heights) + self.GAP * max(0, len(heights) - 1) + self.MARGIN * 2
                )
                self._grow(heights, weights, self.height() - self._minimum_height)
                y = self.MARGIN
                for placement, height in zip(ordered, heights):
                    placement.widget.setGeometry(self.MARGIN, y, avail_w, height)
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
                self._minimum_height = (
                    sum(heights) + self.GAP * max(0, row_count - 1) + self.MARGIN * 2
                )
                self._grow(heights, weights, self.height() - self._minimum_height)

                column_width = (avail_w - self.GAP * 11) / 12
                row_y = []
                y = self.MARGIN
                for height in heights:
                    row_y.append(y)
                    y += height + self.GAP
                for placement in ordered:
                    x = self.MARGIN + round(placement.column * (column_width + self.GAP))
                    right_col = placement.column + placement.column_span
                    if right_col >= 12:
                        width = max(0, self.MARGIN + avail_w - x)
                    else:
                        width = round(
                            column_width * placement.column_span + self.GAP * (placement.column_span - 1)
                        )
                    height = sum(heights[placement.row : placement.row + placement.row_span])
                    height += self.GAP * (placement.row_span - 1)
                    placement.widget.setGeometry(x, row_y[placement.row], width, height)
            self.updateGeometry()
        finally:
            self._reflowing = False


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
            content.refresh()
        self._sync_content_size()

    def resizeEvent(self, event) -> None:  # noqa: N802
        super().resizeEvent(event)
        self._sync_content_size()

    def _sync_content_size(self) -> None:
        content = self.widget()
        if content is None:
            return
        width = max(0, self.viewport().width())
        if hasattr(content, "minimum_height_for_width"):
            min_h = content.minimum_height_for_width(width)
        else:
            min_h = content.minimumSizeHint().height()
        height = max(self.viewport().height(), min_h)
        if content.width() != width or content.height() != height:
            content.resize(width, height)
        elif hasattr(content, "_reflow"):
            content._reflow()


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
    hint = widget.minimumSizeHint()
    if hint.isValid():
        widget.resize(hint)
    scroll.set_content(widget)
    return scroll


class LogPanel(BentoCard):
    """底部常驻任务状态、平滑进度条、可折叠日志抽屉与导出功能。"""

    cancelRequested = Signal()

    _EXPANDED_H = 152
    _NARROW_H = 192
    _COLLAPSED_H = 48

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        self._entries = []
        self._collapsed = False
        super().__init__("运行日志", parent=parent)
        self.setFixedHeight(self._EXPANDED_H)
        self.root_layout.setContentsMargins(14, 10, 14, 10)
        self.root_layout.setSpacing(6)
        self.body.setSpacing(6)

        self.status_dot = StatusPulseDot(self)
        self.state_label = QLabel("就绪", self)
        self.state_label.setObjectName("LogState")
        self.export_button = MaterialButton("导出日志", self)
        self.export_button.setObjectName("QuietButton")
        self.export_button.setMinimumHeight(26)
        self.export_button.clicked.connect(self.export_log)

        self.collapse_button = MaterialButton("收起", self)
        self.collapse_button.setObjectName("QuietButton")
        self.collapse_button.setMinimumHeight(26)
        self.collapse_button.clicked.connect(self.toggle_collapsed)

        self.add_action(self.status_dot)
        self.add_action(self.state_label)
        self.add_action(self.export_button)
        self.add_action(self.collapse_button)

        self.progress_bar = AnimatedProgressBar(self)
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        self.progress_bar.setFormat("就绪")

        self.cancel_button = MaterialButton("中止任务", self)
        self.cancel_button.setObjectName("TonalButton")
        self.cancel_button.setEnabled(False)
        self.cancel_button.setMinimumWidth(96)
        self.cancel_button.clicked.connect(self._request_cancel)

        self.clear_button = MaterialButton("清空日志", self)
        self.clear_button.setObjectName("QuietButton")
        self.clear_button.clicked.connect(self.clear_log)

        self.editor = QPlainTextEdit(self)
        self.editor.setObjectName("LogView")
        self.editor.setReadOnly(True)
        self.editor.setMaximumBlockCount(5000)
        self.editor.setMinimumHeight(52)

        self._controls_narrow = None
        self._controls_holder = QWidget(self)
        self._top_controls = QGridLayout(self._controls_holder)
        self._top_controls.setContentsMargins(0, 0, 0, 0)
        self._top_controls.setSpacing(8)
        self._top_controls.setColumnStretch(0, 1)
        self._button_row = QHBoxLayout()
        self._button_row.setSpacing(6)
        self._button_row.addStretch(1)
        self._button_row.addWidget(self.cancel_button)
        self._button_row.addWidget(self.clear_button)
        self._top_controls.addWidget(self.progress_bar, 0, 0)
        self._top_controls.addLayout(self._button_row, 0, 1)
        self.body.addWidget(self._controls_holder)
        self.body.addWidget(self.editor, 1)

        self._height_anim = QPropertyAnimation(self, b"maximumHeight", self)
        self._height_anim.setDuration(190)
        self._height_anim.setEasingCurve(QEasingCurve.OutCubic)
        self._height_anim.valueChanged.connect(lambda v: self.setMinimumHeight(int(v)))

    @property
    def collapsed(self) -> bool:
        return self._collapsed

    def toggle_collapsed(self) -> None:
        self.set_collapsed(not self._collapsed)

    def set_collapsed(self, collapsed: bool) -> None:
        self._collapsed = bool(collapsed)
        self.collapse_button.setText("展开" if self._collapsed else "收起")
        target = self._COLLAPSED_H if self._collapsed else (
            self._NARROW_H if self._controls_narrow else self._EXPANDED_H
        )
        self._controls_holder.setVisible(not self._collapsed)
        self.editor.setVisible(not self._collapsed)

        if motion_enabled() and self.isVisible():
            self._height_anim.stop()
            self._height_anim.setStartValue(self.height())
            self._height_anim.setEndValue(target)
            self._height_anim.start()
        else:
            self.setFixedHeight(target)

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
        if not self._collapsed:
            self.setFixedHeight(self._NARROW_H if narrow else self._EXPANDED_H)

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
        stamp_color = "#8F97AA" if dark else GREY_TEXT
        text = html.escape(message).replace("\n", "<br/>")
        return (
            f'<span style="color:{stamp_color}">[{stamp}]</span> '
            f'<span style="color:{color}">{text}</span>'
        )

    def update_elevation(self, theme: str) -> None:
        super().update_elevation(theme)
        if hasattr(self, "status_dot"):
            self.status_dot.update()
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
            self.status_dot.set_state("idle")
            return
        self.progress_bar.setRange(0, total)
        self.progress_bar.setValue(min(current, total))
        percent = int(current * 100 / total) if total else 0
        self.progress_bar.setFormat(f"{percent}%  ({current}/{total})")
        self.state_label.setText("处理中")
        self.status_dot.set_state("running")

    def reset_progress(self) -> None:
        self.set_progress(0, 0)

    def clear_log(self) -> None:
        self._entries.clear()
        self.editor.clear()

    def export_log(self) -> None:
        if not self._entries:
            self.append("当前没有可导出的日志记录", "warn")
            return
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        default_dir = user_settings().value("dialogs/input_dir", "", type=str)
        suggested = os.path.join(default_dir, f"PrismSheet_日志_{stamp}.txt") if default_dir else f"PrismSheet_日志_{stamp}.txt"
        path, _ = QFileDialog.getSaveFileName(self, "导出运行日志", suggested, "文本文件 (*.txt)")
        if not path:
            return
        try:
            with open(path, "w", encoding="utf-8") as fh:
                for ts, msg, lvl in self._entries:
                    fh.write(f"[{ts}] [{lvl.upper()}] {msg}\n")
            self.append(f"日志已导出：{path}", "success")
        except OSError as exc:
            self.append(f"导出日志失败：{exc}", "error")

    def _request_cancel(self) -> None:
        self.cancel_button.setEnabled(False)
        self.cancel_button.setText("正在中止…")
        self.state_label.setText("正在中止")
        self.status_dot.set_state("cancelling")
        self.cancelRequested.emit()

    def set_cancel_enabled(self, enabled: bool) -> None:
        self.cancel_button.setText("中止任务")
        self.cancel_button.setEnabled(enabled)
        self.state_label.setText("处理中" if enabled else "就绪")
        self.status_dot.set_state("running" if enabled else "idle")


class FileListPanel(BentoCard):
    """文件输入卡片：拖拽、粘贴、选择、排序/移序、快速筛选、递归与计数。"""

    filesChanged = Signal(list)
    message = Signal(str, str)

    def __init__(
        self,
        title: str = "待处理文件",
        excel_only: bool = True,
        hint_text: str = "把 Excel 文件或整个文件夹拖到这里（支持 Ctrl+V 粘贴）",
        subtitle: str = "",
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(title, subtitle, parent)
        self.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Expanding)
        self._excel_only = excel_only
        self._raw_paths: List[str] = []
        self._excluded: set = set()

        self.count_label = QLabel("共 0 个文件", self)
        self.count_label.setObjectName("MetaBadge")
        self.add_action(self.count_label)

        self.list_widget = DropListWidget(self)
        self.list_widget.setObjectName("DropList")
        self.list_widget.setMinimumHeight(124)
        self.list_widget.set_hint_text(hint_text)
        self.list_widget.setContextMenuPolicy(Qt.CustomContextMenu)
        self.list_widget.pathsDropped.connect(self.add_paths)
        self.list_widget.deleteRequested.connect(self.remove_selected)
        self.list_widget.customContextMenuRequested.connect(self._on_context_menu)

        self.btn_files = MaterialButton("选择文件", self)
        self.btn_folder = MaterialButton("选择文件夹", self)
        self.btn_remove = MaterialButton("移除", self)
        self.btn_clear = MaterialButton("清空", self)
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

        self.filter_edit = QLineEdit(self)
        self.filter_edit.setPlaceholderText("搜索文件（仍处理全部）…")
        self.filter_edit.setClearButtonEnabled(True)
        self.filter_edit.textChanged.connect(self._apply_filter)

        self.btn_up = MaterialButton("↑", self)
        self.btn_up.setObjectName("TonalButton")
        self.btn_up.setFixedWidth(34)
        self.btn_up.setToolTip("上移选中文件（调整合并或序号顺序）")
        self.btn_up.clicked.connect(lambda: self.move_selected(-1))

        self.btn_down = MaterialButton("↓", self)
        self.btn_down.setObjectName("TonalButton")
        self.btn_down.setFixedWidth(34)
        self.btn_down.setToolTip("下移选中文件（调整合并或序号顺序）")
        self.btn_down.clicked.connect(lambda: self.move_selected(1))

        self.btn_sort = MaterialButton("排序", self)
        self.btn_sort.setObjectName("TonalButton")
        self.btn_sort.setToolTip("对列表中的文件按名称或修改时间排序")
        sort_menu = QMenu(self.btn_sort)
        sort_menu.addAction("按名称升序 (A → Z)", lambda: self.sort_files("name_asc"))
        sort_menu.addAction("按名称降序 (Z → A)", lambda: self.sort_files("name_desc"))
        sort_menu.addAction("按修改时间 (最新在前)", lambda: self.sort_files("mtime_desc"))
        sort_menu.addAction("按修改时间 (最早在前)", lambda: self.sort_files("mtime_asc"))
        self.btn_sort.setMenu(sort_menu)

        buttons = QHBoxLayout()
        buttons.setSpacing(6)
        buttons.addWidget(self.btn_files)
        buttons.addWidget(self.btn_folder)
        buttons.addWidget(self.btn_remove)
        buttons.addWidget(self.btn_clear)
        buttons.addStretch(1)
        buttons.addWidget(self.recursive_check)

        tools = QHBoxLayout()
        tools.setSpacing(6)
        tools.addWidget(self.filter_edit, 1)
        tools.addWidget(self.btn_up)
        tools.addWidget(self.btn_down)
        tools.addWidget(self.btn_sort)

        self.body.addWidget(self.list_widget, 1)
        self.body.addLayout(buttons)
        self.body.addLayout(tools)

    def files(self) -> List[str]:
        return [self.list_widget.item(i).data(Qt.UserRole) for i in range(self.list_widget.count())]

    def set_files(self, files: List[str]) -> None:
        self.list_widget.clear()
        self._raw_paths = [str(f) for f in files]
        self._excluded = set()
        for path in self._raw_paths:
            self._append_item(path)
        self._apply_filter(self.filter_edit.text())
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

        self._apply_filter(self.filter_edit.text())
        self._refresh_count()
        if added:
            self.message.emit(f"新增 {added} 个文件，当前共 {self.list_widget.count()} 个", "info")
        elif not found:
            hint = "（当前只接收 Excel：.xlsx / .xlsm / .xls）" if self._excel_only else ""
            self.message.emit(f"拖入或选择的内容中没有找到可处理的文件{hint}", "warn")
        else:
            self.message.emit("没有新增文件（这些文件已在列表中）", "info")
        self.filesChanged.emit(self.files())

    def move_selected(self, delta: int) -> None:
        rows = sorted(self.list_widget.row(item) for item in self.list_widget.selectedItems())
        if not rows:
            self.message.emit("请先在列表中选中要调整顺序的文件", "warn")
            return
        count = self.list_widget.count()
        if delta < 0:
            if rows[0] == 0:
                return
            for row in rows:
                item = self.list_widget.takeItem(row)
                self.list_widget.insertItem(row - 1, item)
                item.setSelected(True)
        elif delta > 0:
            if rows[-1] >= count - 1:
                return
            for row in reversed(rows):
                item = self.list_widget.takeItem(row)
                self.list_widget.insertItem(row + 1, item)
                item.setSelected(True)
        self.filesChanged.emit(self.files())

    def move_selected_to_top(self) -> None:
        rows = sorted(self.list_widget.row(item) for item in self.list_widget.selectedItems())
        if not rows or rows == list(range(len(rows))):
            return
        picked = []
        for row in reversed(rows):
            picked.insert(0, self.list_widget.takeItem(row))
        for idx, item in enumerate(picked):
            self.list_widget.insertItem(idx, item)
            item.setSelected(True)
        self.filesChanged.emit(self.files())

    def sort_files(self, mode: str) -> None:
        paths = self.files()
        if len(paths) < 2:
            return
        if mode == "name_asc":
            paths.sort(key=lambda p: (os.path.basename(p).casefold(), p.casefold()))
        elif mode == "name_desc":
            paths.sort(key=lambda p: (os.path.basename(p).casefold(), p.casefold()), reverse=True)
        elif mode == "mtime_desc":
            paths.sort(key=lambda p: os.path.getmtime(p) if os.path.exists(p) else 0.0, reverse=True)
        elif mode == "mtime_asc":
            paths.sort(key=lambda p: os.path.getmtime(p) if os.path.exists(p) else 0.0)
        self.list_widget.clear()
        for path in paths:
            self._append_item(path)
        self._apply_filter(self.filter_edit.text())
        self._refresh_count()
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
        self.filter_edit.clear()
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
            self.filter_edit,
            self.btn_up,
            self.btn_down,
            self.btn_sort,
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
        self._apply_filter(self.filter_edit.text())
        self._refresh_count()
        self.filesChanged.emit(self.files())

    def filter_notice(self) -> str:
        hidden = sum(self.list_widget.item(i).isHidden() for i in range(self.list_widget.count()))
        return f"搜索只影响显示，隐藏的 {hidden} 个文件也在处理范围内。\n\n" if hidden else ""

    def _apply_filter(self, keyword: str) -> None:
        needle = keyword.strip().casefold()
        for i in range(self.list_widget.count()):
            item = self.list_widget.item(i)
            path = str(item.data(Qt.UserRole) or "")
            visible = not needle or needle in os.path.basename(path).casefold() or needle in path.casefold()
            item.setHidden(not visible)
        self._refresh_count()

    def _append_item(self, path: str) -> None:
        name = os.path.basename(path)
        parent_name = os.path.basename(os.path.dirname(path)) or os.path.dirname(path)
        display = f"{name}  ·  {parent_name}" if parent_name else name
        item = QListWidgetItem(display)
        item.setData(Qt.UserRole, path)
        item.setToolTip(path)
        self.list_widget.addItem(item)

    def _refresh_count(self) -> None:
        total = self.list_widget.count()
        if self.filter_edit.text().strip():
            shown = sum(1 for i in range(total) if not self.list_widget.item(i).isHidden())
            self.count_label.setText(f"显示 {shown}/{total} 个文件")
        else:
            self.count_label.setText(f"共 {total} 个文件")

    def _on_context_menu(self, pos) -> None:
        menu = QMenu(self)
        has_sel = bool(self.list_widget.selectedItems())
        act_up = menu.addAction("上移", lambda: self.move_selected(-1))
        act_down = menu.addAction("下移", lambda: self.move_selected(1))
        act_top = menu.addAction("移至顶部", self.move_selected_to_top)
        menu.addSeparator()
        act_open = menu.addAction("打开所在文件夹", self._open_selected_location)
        act_del = menu.addAction("移除选中", self.remove_selected)
        for act in (act_up, act_down, act_top, act_open, act_del):
            act.setEnabled(has_sel)
        menu.exec(self.list_widget.viewport().mapToGlobal(pos))

    def _open_selected_location(self) -> None:
        items = self.list_widget.selectedItems()
        if not items:
            return
        path = items[0].data(Qt.UserRole)
        if path:
            try:
                open_output_location(path)
            except OSError as exc:
                self.message.emit(str(exc), "error")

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

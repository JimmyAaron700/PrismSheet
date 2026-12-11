# -*- coding: utf-8 -*-
"""ui.main_window —— 主窗口：M3 分段胶囊导航切换三大模块 + 底部可折叠日志。"""

from __future__ import annotations

from typing import Optional

from PySide6.QtCore import Qt
from PySide6.QtGui import QAction, QCloseEvent, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QApplication,
    QFrame,
    QHBoxLayout,
    QLabel,
    QMainWindow,
    QMessageBox,
    QVBoxLayout,
    QWidget,
)

from workers.runner import TaskRunner

from .drop_list import extract_clipboard_paths
from .merge_tab import MergeTab
from .motion import MaterialButton, WorkspaceTabs
from .rename_tab import RenameTab
from .settings import user_settings
from .split_tab import SplitTab
from .theme import apply_theme, make_app_icon, resolve_theme_name
from .widgets import LogPanel

APP_VERSION = "1.1.0"
APP_TITLE = f"PrismSheet v{APP_VERSION} —— 本地 Excel 批处理工具"
PRIVACY_MESSAGE = "本地处理 · 公式求值与拦截 · 输出防覆盖"


class MainWindow(QMainWindow):
    """主窗口。"""

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self._settings = user_settings()
        saved_theme = self._settings.value("ui/theme", "", type=str).strip()
        self._theme_name = resolve_theme_name(saved_theme or None)
        self.setWindowTitle(APP_TITLE)
        self.setWindowIcon(make_app_icon())
        geometry = self._settings.value("window/geometry")
        if geometry is None or not self.restoreGeometry(geometry):
            self.resize(1240, 860)
        self.setMinimumSize(980, 680)

        # ---- 底部常驻：进度条 + 可折叠日志 ----
        self.log_panel = LogPanel(self)

        # ---- 任务调度器（全局唯一主任务）----
        self.runner = TaskRunner(self.log_panel, self)
        self.runner.busyChanged.connect(self._on_busy_changed)
        self.log_panel.cancelRequested.connect(self.runner.cancel)

        # ---- 三大页签：Material 3 分段胶囊导航 ----
        self.merge_tab = MergeTab(self.runner, self)
        self.split_tab = SplitTab(self.runner, self)
        self.rename_tab = RenameTab(self.runner, self)
        self.tabs = WorkspaceTabs(self)
        self.tabs.addTab(self.merge_tab, "多表合并")
        self.tabs.addTab(self.split_tab, "按列拆分")
        self.tabs.addTab(self.rename_tab, "批量重命名")

        # ---- Material 应用栏：品牌、隐私承诺、主题入口 ----
        app_header = QFrame(self)
        app_header.setObjectName("AppHeader")
        header_layout = QHBoxLayout(app_header)
        header_layout.setContentsMargins(4, 0, 4, 0)
        header_layout.setSpacing(10)

        brand_icon = QLabel(self)
        brand_icon.setObjectName("BrandIcon")
        brand_icon.setPixmap(make_app_icon().pixmap(40, 40))
        header_layout.addWidget(brand_icon, 0, Qt.AlignVCenter)

        brand_text = QVBoxLayout()
        brand_text.setSpacing(1)
        title = QLabel("PrismSheet", self)
        title.setObjectName("AppTitle")
        subtitle = QLabel("本地 Excel 批处理工作台 · Bento M3", self)
        subtitle.setObjectName("AppSubtitle")
        brand_text.addWidget(title)
        brand_text.addWidget(subtitle)
        header_layout.addLayout(brand_text)

        version = QLabel(f"v{APP_VERSION}", self)
        version.setObjectName("VersionBadge")
        header_layout.addWidget(version, 0, Qt.AlignVCenter)
        header_layout.addStretch(1)

        self.banner = QLabel(PRIVACY_MESSAGE, self)
        self.banner.setObjectName("Banner")
        header_layout.addWidget(self.banner, 0, Qt.AlignVCenter)

        self.theme_button = MaterialButton("", self)
        self.theme_button.setObjectName("TonalButton")
        self.theme_button.setCheckable(True)
        self.theme_button.setMinimumWidth(104)
        self.theme_button.clicked.connect(self._toggle_theme)
        self._sync_theme_button()
        header_layout.addWidget(self.theme_button, 0, Qt.AlignVCenter)

        central = QWidget(self)
        layout = QVBoxLayout(central)
        layout.setContentsMargins(18, 6, 18, 10)
        layout.setSpacing(8)
        layout.addWidget(app_header)
        layout.addWidget(self.tabs, 1)
        layout.addWidget(self.log_panel, 0)

        self.setCentralWidget(central)
        self._build_menu()
        self._install_shortcuts()
        self.statusBar().showMessage("就绪 · 所有文件仅在本机处理（支持 Ctrl+1/2/3 切换页签，Ctrl+V 粘贴文件）")

        self.log_panel.append("PrismSheet 已启动。支持拖入文件/文件夹、Ctrl+V 粘贴路径及未缓存公式本地求值。", "info")

    # ------------------------------------------------------------------
    def _install_shortcuts(self) -> None:
        QShortcut(QKeySequence("Ctrl+1"), self, activated=lambda: self.tabs.setCurrentIndex(0))
        QShortcut(QKeySequence("Ctrl+2"), self, activated=lambda: self.tabs.setCurrentIndex(1))
        QShortcut(QKeySequence("Ctrl+3"), self, activated=lambda: self.tabs.setCurrentIndex(2))
        QShortcut(QKeySequence("Ctrl+V"), self, activated=self._paste_paths_to_active_tab)

    def _paste_paths_to_active_tab(self) -> None:
        if self.runner.busy:
            return
        focus = QApplication.focusWidget()
        if focus is not None and focus.inherits("QLineEdit") and not getattr(focus, "isReadOnly", lambda: False)():
            return  # 保留输入框自身的文本粘贴
        paths = extract_clipboard_paths()
        if not paths:
            return
        current = self.tabs.currentWidget()
        if current is self.merge_tab:
            self.merge_tab.file_panel.add_paths(paths)
        elif current is self.split_tab:
            self.split_tab.file_picker.receive_paths(paths)
        elif current is self.rename_tab:
            self.rename_tab.file_panel.add_paths(paths)

    # ------------------------------------------------------------------
    def _sync_theme_button(self) -> None:
        dark = self._theme_name == "constructivist"
        self.theme_button.setText("浅色主题" if dark else "深色主题")
        self.theme_button.setChecked(dark)
        self.theme_button.setToolTip("切换 Material Design 3 浅色 / 深色主题，选择会自动保存")

    def _toggle_theme(self) -> None:
        target = "light" if self._theme_name == "constructivist" else "constructivist"
        app = QApplication.instance()
        if app is None:
            return
        self._theme_name = apply_theme(app, target)
        self._settings.setValue("ui/theme", self._theme_name)
        self._sync_theme_button()

    # ------------------------------------------------------------------
    def _build_menu(self) -> None:
        file_menu = self.menuBar().addMenu("文件(&F)")
        quit_action = QAction("退出(&Q)", self)
        quit_action.setShortcut(QKeySequence("Ctrl+Q"))
        quit_action.triggered.connect(self.close)
        file_menu.addAction(quit_action)

        help_menu = self.menuBar().addMenu("帮助(&H)")
        about_action = QAction("关于(&A)", self)
        about_action.triggered.connect(self._show_about)
        help_menu.addAction(about_action)

    def _show_about(self) -> None:
        QMessageBox.information(
            self,
            "关于 PrismSheet",
            f"PrismSheet v{APP_VERSION} —— 本地 Excel 批处理工具\n\n"
            "· 多表合并：单 Sheet 纵向合并 / 多 Sheet 工作簿 / 合并全部工作表\n"
            "· 按列拆分：独立文件 / 多 Sheet 工作簿 / 模糊搜索列与实时分组预览\n"
            "· 批量重命名：前缀/后缀/替换/大小写/序号/实时预览/安全撤销\n"
            "· 安全防护：本地安全公式求值、错误单元格拦截、非法控制字符清洗\n\n"
            "双引擎：pandas 极速模式 + openpyxl 保真模式",
        )

    # ------------------------------------------------------------------
    def _on_busy_changed(self, busy: bool) -> None:
        """任务开始/结束：统一禁用/恢复三个页签的操作控件。"""
        for tab in (self.merge_tab, self.split_tab, self.rename_tab):
            tab.set_busy(busy)
        self.log_panel.set_cancel_enabled(busy)
        self.banner.setText("任务执行中 · 可在运行日志中中止" if busy else PRIVACY_MESSAGE)
        self.statusBar().showMessage("任务执行中…" if busy else "就绪 · 所有文件仅在本机处理")

    # ------------------------------------------------------------------
    def _save_settings(self) -> None:
        self._settings.setValue("window/geometry", self.saveGeometry())
        for tab in (self.merge_tab, self.split_tab, self.rename_tab):
            tab.save_settings()
        self._settings.sync()

    def closeEvent(self, event: QCloseEvent) -> None:  # noqa: N802
        """关闭窗口前确保**所有**后台线程（主任务 + 拆分页的扫描任务）都已退出。"""
        if self.runner.busy:
            answer = QMessageBox.question(
                self,
                "任务仍在执行",
                "当前有任务正在执行，确定要取消并退出吗？",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )
            if answer != QMessageBox.Yes:
                event.ignore()
                return
        if not self.runner.shutdown(5000):
            QMessageBox.warning(self, "提示", "任务尚未安全退出，请稍后再试关闭窗口。")
            event.ignore()
            return

        if not self.split_tab.shutdown_scans(3000):
            QMessageBox.warning(self, "提示", "后台读取尚未结束，请稍后再试关闭窗口。")
            event.ignore()
            return

        if not self.merge_tab.shutdown_scans(3000):
            QMessageBox.warning(self, "提示", "表头探测尚未结束，请稍后再试关闭窗口。")
            event.ignore()
            return

        self._save_settings()
        self.runner.release_finished()
        event.accept()

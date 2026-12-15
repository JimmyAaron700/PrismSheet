# -*- coding: utf-8 -*-
"""ui.main_window —— 主窗口：M3 分段胶囊导航切换工作区页面 + 底部可折叠日志。"""

from __future__ import annotations

from functools import partial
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

from version import APP_VERSION
from workers.runner import TaskRunner

from .catalog import PAGES, PageSpec, validate_pages
from .drop_list import extract_clipboard_paths
from .motion import MaterialButton, WorkspaceTabs
from .page import WorkspacePage
from .settings import user_settings
from .theme import apply_theme, make_app_icon, resolve_theme_name
from .widgets import LogPanel

APP_TITLE = f"PrismSheet v{APP_VERSION} —— 本地 Excel 批处理工具"
PRIVACY_MESSAGE = "本地处理 · 公式求值与拦截 · 输出防覆盖"


class MainWindow(QMainWindow):
    """主窗口。"""

    def __init__(self, parent: Optional[QWidget] = None, *, pages: tuple[PageSpec, ...] = PAGES) -> None:
        super().__init__(parent)
        validate_pages(pages)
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

        self.tabs = WorkspaceTabs(self)
        self._specs = pages
        self.pages: dict[str, WorkspacePage] = {}
        self._build_pages()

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
        self.statusBar().showMessage(self._ready_message)

        self.log_panel.append("PrismSheet 已启动。支持拖入文件/文件夹、Ctrl+V 粘贴路径及未缓存公式本地求值。", "info")

    # ------------------------------------------------------------------
    def _build_pages(self) -> None:
        for spec in self._specs:
            page = spec.page_type(self.runner, self.tabs)
            self.pages[spec.key] = page
            self.tabs.addTab(page, spec.title)

    # 保留原有调用方使用的具名页面入口，导航与任务分发只依赖注册清单。
    @property
    def merge_tab(self):
        return self.pages["merge"]

    @property
    def split_tab(self):
        return self.pages["split"]

    @property
    def rename_tab(self):
        return self.pages["rename"]

    def _install_shortcuts(self) -> None:
        keys = []
        for spec in self._specs:
            if spec.shortcut is not None:
                keys.append(str(spec.shortcut))
                QShortcut(
                    QKeySequence(f"Ctrl+{spec.shortcut}"), self,
                    activated=partial(self.tabs.setCurrentWidget, self.pages[spec.key]),
                )
        hint = f"Ctrl+{'/'.join(keys)} 切换页签，" if keys else ""
        self._ready_message = f"就绪 · 所有文件仅在本机处理（支持 {hint}Ctrl+V 粘贴文件）"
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
        if isinstance(current, WorkspacePage):
            current.receive_paths(paths)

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
        details = "".join(f"· {spec.title}：{spec.description}\n" for spec in self._specs)
        QMessageBox.information(
            self,
            "关于 PrismSheet",
            f"PrismSheet v{APP_VERSION} —— 本地 Excel 批处理工具\n\n"
            f"{details}"
            "· 安全防护：本地安全公式求值、错误单元格拦截、非法控制字符清洗\n\n"
            "双引擎：pandas 极速模式 + openpyxl 保真模式",
        )

    # ------------------------------------------------------------------
    def _on_busy_changed(self, busy: bool) -> None:
        """任务开始/结束：统一禁用/恢复各页签的操作控件。"""
        for tab in self.pages.values():
            tab.set_busy(busy)
        self.log_panel.set_cancel_enabled(busy)
        self.banner.setText("任务执行中 · 可在运行日志中中止" if busy else PRIVACY_MESSAGE)
        self.statusBar().showMessage("任务执行中…" if busy else self._ready_message)

    # ------------------------------------------------------------------
    def _save_settings(self) -> None:
        self._settings.setValue("window/geometry", self.saveGeometry())
        for tab in self.pages.values():
            tab.save_settings()
        self._settings.sync()

    def closeEvent(self, event: QCloseEvent) -> None:  # noqa: N802
        """关闭窗口前确保**所有**后台线程（主任务 + 各页扫描任务）都已退出。"""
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

        for spec in self._specs:
            if not self.pages[spec.key].shutdown_scans(3000):
                QMessageBox.warning(self, "提示", f"「{spec.title}」后台读取尚未结束，请稍后再试关闭窗口。")
                event.ignore()
                return

        self._save_settings()
        self.runner.release_finished()
        event.accept()

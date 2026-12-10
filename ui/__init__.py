# -*- coding: utf-8 -*-
"""ui 包 —— 界面层。

只负责"收集参数 + 展示结果"，不含任何 Excel 处理逻辑；
所有耗时操作都交给 workers 层，自身永不阻塞事件循环。
"""

from .drop_list import DropListWidget, SingleFilePicker
from .main_window import MainWindow
from .merge_tab import MergeTab
from .rename_tab import RenameTab
from .split_tab import SplitTab
from .theme import (
    APP_STYLESHEET,
    DEFAULT_THEME,
    LIGHT_STYLESHEET,
    THEMES,
    apply_theme,
    make_app_icon,
)
from .widgets import BentoCard, BentoGrid, FileListPanel, LogPanel

__all__ = [
    "DropListWidget",
    "SingleFilePicker",
    "MainWindow",
    "MergeTab",
    "SplitTab",
    "RenameTab",
    "APP_STYLESHEET",
    "LIGHT_STYLESHEET",
    "DEFAULT_THEME",
    "THEMES",
    "apply_theme",
    "make_app_icon",
    "BentoCard",
    "BentoGrid",
    "FileListPanel",
    "LogPanel",
]

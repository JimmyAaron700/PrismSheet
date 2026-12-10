# -*- coding: utf-8 -*-
"""PrismSheet 用户偏好设置（QSettings 统一入口）。"""

from __future__ import annotations

import os

from PySide6.QtCore import QSettings

ORGANIZATION_NAME = "PrismSheet"
APPLICATION_NAME = "PrismSheet"


def user_settings() -> QSettings:
    """返回当前用户配置，并尊重 ``QSettings.setDefaultFormat``。

    正常桌面运行时默认格式是 ``NativeFormat``（Windows 注册表），行为不变；
    自动化测试会在创建 QApplication 前切换为 IniFormat 并设置临时目录，
    从而避免读写真实用户配置。
    """
    return QSettings(
        QSettings.defaultFormat(), QSettings.UserScope, ORGANIZATION_NAME, APPLICATION_NAME
    )


def remember_input_directory(paths) -> None:
    """记住最近一次拖入或选择的文件目录，供后续文件对话框使用。"""
    for raw in paths or []:
        path = os.path.abspath(str(raw))
        folder = path if os.path.isdir(path) else os.path.dirname(path)
        if folder and os.path.isdir(folder):
            settings = user_settings()
            settings.setValue("dialogs/input_dir", folder)
            return

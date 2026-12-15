# -*- coding: utf-8 -*-
"""PrismSheet 程序入口。

运行（务必在 .venv 激活状态下）::

    python main.py

打包成 exe 后没有控制台，任何未捕获的异常都会"一闪而过"。
因此这里做了两道兜底：

* ``sys.excepthook`` 记录未处理异常（写崩溃日志 + 弹窗提示），不让程序静默消失；
* 入口整体包在 try/except 里，启动阶段的异常（缺 DLL、依赖缺失等）同样给出提示。
"""

from __future__ import annotations

import os
import sys
import tempfile
import traceback

# 冻结成 exe 后仍能按包路径找到 ui / workers / core
if getattr(sys, "frozen", False):
    sys.path.insert(0, os.path.dirname(sys.executable))

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QApplication, QMessageBox

from ui.main_window import MainWindow
from version import APP_VERSION
from ui.theme import make_app_icon

APP_NAME = "PrismSheet"


def crash_log_path() -> str:
    """崩溃日志路径：``%TEMP%\\PrismSheet\\crash.log``（打包成 exe 后不污染程序目录）。"""
    return os.path.join(tempfile.gettempdir(), APP_NAME, "crash.log")


def report_exception(exc_type, exc_value, exc_tb) -> None:
    """把未处理异常写入崩溃日志，并尽量弹窗告知用户（不递归、不再抛出）。"""
    text = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
    try:
        os.makedirs(os.path.dirname(crash_log_path()), exist_ok=True)
        with open(crash_log_path(), "a", encoding="utf-8") as fh:
            fh.write(text + "\n")
    except OSError:
        pass
    app = QApplication.instance()
    if app is not None:
        try:
            QMessageBox.critical(
                None,
                "PrismSheet 出现未处理的异常",
                f"{exc_type.__name__}: {exc_value}\n\n"
                f"程序已尽量继续运行。详细信息已写入：\n{crash_log_path()}",
            )
        except Exception:  # noqa: BLE001
            pass


def install_excepthook() -> None:
    sys.excepthook = report_exception
    if sys.stderr is None:  # --windowed 打包后 stderr 为 None，避免 PySide6 打印 traceback 时报错
        sys.stderr = open(os.devnull, "w", encoding="utf-8")


def main() -> int:
    # 高 DPI 缩放：按屏幕实际比例取整，避免 125%/150% 下界面发虚
    QApplication.setHighDpiScaleFactorRoundingPolicy(
        Qt.HighDpiScaleFactorRoundingPolicy.PassThrough
    )

    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setApplicationDisplayName(APP_NAME)
    app.setApplicationVersion(APP_VERSION)
    app.setOrganizationName(APP_NAME)
    app.setWindowIcon(make_app_icon())
    install_excepthook()

    from ui.settings import user_settings
    from ui.theme import apply_theme

    saved_theme = user_settings().value("ui/theme", "", type=str).strip()
    apply_theme(app, saved_theme or None)

    window = MainWindow()
    window.show()
    exit_code = app.exec()

    # 事件循环已退出：此刻所有后台线程都已结束（closeEvent 已保证）。
    # 趁 QApplication 还存活时销毁窗口（MainWindow 无父对象，引用归零即删除 C++ 对象），
    # 避免把 Qt 对象的析构留到解释器退出阶段
    del window
    return exit_code


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:  # noqa: BLE001 — 启动阶段异常：写日志并弹窗，而不是一闪而过
        report_exception(type(exc), exc, exc.__traceback__)
        raise SystemExit(1)

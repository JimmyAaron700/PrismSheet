# -*- coding: utf-8 -*-
"""UI 冒烟测试：无显示器环境下验证拖拽、页签联动、线程生命周期与主题。

    .venv\\Scripts\\python.exe tests\\test_ui_smoke.py

说明：
* 弹窗会被替换成"只记录、不阻塞"的桩函数，避免测试卡在 QMessageBox 上；
* 通过 ``QT_QPA_PLATFORM=offscreen`` 无头运行，不需要真实显示器；
* 临时文件默认放在系统临时目录，可用环境变量 ``PRISMSHEET_TEST_TMP`` 指到别处；
* 测试结束会关闭窗口、等待后台线程退出，再清理临时目录。
"""

from __future__ import annotations

import os
import shutil
import sys
import tempfile
import time
import traceback
from unittest import mock

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from PySide6.QtCore import QEvent, QMimeData, QPoint, QPointF, QRect, QSettings, Qt, QUrl  # noqa: E402
from PySide6.QtGui import QShortcut  # noqa: E402
from PySide6.QtGui import QDragEnterEvent, QDragLeaveEvent, QDropEvent, QFontDatabase, QImage, QMouseEvent, QPainter  # noqa: E402
from PySide6.QtWidgets import (  # noqa: E402
    QApplication,
    QHeaderView,
    QLabel,
    QMessageBox,
    QScrollArea,
    QStyle,
    QStyleFactory,
    QStyleOption,
)

import workers.merge_worker as merge_worker  # noqa: E402
import workers.split_worker as split_worker  # noqa: E402
from core.common import LOCKED_HINT, NO_WRITE_HINT, ExcelFileError  # noqa: E402
from scripts.make_sample_data import make_ledger, make_sales  # noqa: E402
from ui.catalog import PAGES, PageSpec, validate_pages  # noqa: E402
from ui.page import WorkspacePage  # noqa: E402
from ui.main_window import MainWindow  # noqa: E402
from version import APP_VERSION  # noqa: E402
from ui.motion import MaterialButton, MaterialSegmentedBar, WorkspaceTabs  # noqa: E402
from ui.settings import user_settings  # noqa: E402
from ui.theme import MaterialStyle, apply_theme, make_app_icon, resource_path  # noqa: E402
from ui.widgets import BentoCard, LogPanel  # noqa: E402

PASSED = 0
DIALOGS = {"critical": [], "warning": [], "information": [], "messages": []}


def check(condition: bool, label: str) -> None:
    global PASSED
    if not condition:
        raise AssertionError(label)
    PASSED += 1
    print(f"  [PASS] {label}")


def stub_dialogs() -> None:
    """把阻塞式弹窗替换成记录调用的桩（问题框一律回答 Yes）。"""

    def record(name):
        def _stub(*args, **kwargs):
            DIALOGS[name].append(args[2] if len(args) > 2 else "")
            return QMessageBox.Ok

        return staticmethod(_stub)

    QMessageBox.information = record("information")
    QMessageBox.warning = record("warning")
    QMessageBox.critical = record("critical")
    QMessageBox.question = staticmethod(lambda *a, **k: QMessageBox.Yes)


def simulate_drop(widget, paths) -> None:
    """构造真实的 QDropEvent，模拟从资源管理器拖入文件。"""
    mime = QMimeData()
    mime.setUrls([QUrl.fromLocalFile(p) for p in paths])
    event = QDropEvent(QPointF(10, 10), Qt.CopyAction, mime, Qt.LeftButton, Qt.NoModifier)
    widget.dropEvent(event)


def simulate_drag_enter(widget, paths):
    mime = QMimeData()
    mime.setUrls([QUrl.fromLocalFile(p) for p in paths])
    event = QDragEnterEvent(QPoint(10, 10), Qt.CopyAction, mime, Qt.LeftButton, Qt.NoModifier)
    widget.dragEnterEvent(event)
    return event


def pump(app: QApplication, predicate, timeout_ms: int = 20000) -> bool:
    """转动事件循环直到 predicate 成立（用于等待后台线程结果回到主线程）。"""
    elapsed = 0
    while elapsed < timeout_ms:
        app.processEvents()
        if predicate():
            return True
        time.sleep(0.02)
        elapsed += 20
    return False


def wait_idle(app: QApplication, window: MainWindow, timeout_ms: int = 20000) -> bool:
    return pump(app, lambda: not window.runner.busy, timeout_ms)


def _combo_items(combo) -> list:
    return [combo.itemText(i) for i in range(combo.count())]


def temp_base_dir():
    base = os.path.normpath(os.environ.get("PRISMSHEET_TEST_TMP", "").strip())
    if not base or base == ".":
        return None
    os.makedirs(base, exist_ok=True)
    return base


def remove_tree(path: str, attempts: int = 6, delay: float = 0.25) -> bool:
    """带重试的目录清理（新建文件可能被杀毒/索引器短暂占用）。"""
    for attempt in range(attempts):
        shutil.rmtree(path, ignore_errors=True)
        if not os.path.exists(path):
            return True
        time.sleep(delay * (attempt + 1))
    return not os.path.exists(path)


# --------------------------------------------------------------------------
def test_window_and_theme(app, window) -> None:
    print("\n=== 主窗口与主题 ===")
    check(isinstance(window.tabs, WorkspaceTabs), "使用 M3 分段胶囊工作区切换器 WorkspaceTabs")
    check(isinstance(window.tabs.tabBar(), MaterialSegmentedBar), "顶部导航为 MaterialSegmentedBar")
    check(window.tabs.count() == 5, "五个页签")
    check(window.merge_tab is window.tabs.widget(0), "页签顺序：合并 → 拆分 → 重命名")
    for index, name in enumerate(("合并", "拆分", "重命名", "两表比对", "数据整理")):
        window.tabs.setCurrentIndex(index)
        app.processEvents()
        check(window.tabs.currentIndex() == index, f"{name}页签可正常切换")
    window.tabs.setCurrentIndex(0)
    settings = user_settings()
    check(settings.fileName().lower().endswith(".ini"), "QSettings 已隔离到临时 INI 而非系统注册表")
    settings.setValue("qa/smoke_roundtrip", "saved")
    settings.sync()
    check(user_settings().value("qa/smoke_roundtrip") == "saved",
          "QSettings 配置键可写入并重新读取")
    settings.remove("qa/smoke_roundtrip")
    settings.sync()
    check(not settings.contains("qa/smoke_roundtrip"), "测试配置键已清理")
    check(window.windowIcon().isNull() is False, "窗口带有应用图标")
    source_icon = resource_path("assets/icon.ico")
    check(source_icon.is_file(), "源码模式可定位 assets/icon.ico")
    with tempfile.TemporaryDirectory(prefix="prismsheet_resource_", dir=temp_base_dir()) as frozen_root:
        frozen_assets = os.path.join(frozen_root, "assets")
        os.makedirs(frozen_assets, exist_ok=True)
        shutil.copy2(source_icon, os.path.join(frozen_assets, "icon.ico"))
        with mock.patch.object(sys, "frozen", True, create=True), \
                mock.patch.object(sys, "_MEIPASS", frozen_root, create=True):
            check(str(resource_path("assets/icon.ico")) == os.path.join(frozen_root, "assets", "icon.ico"),
                  "PyInstaller 模式按 _MEIPASS 定位资源")
            check(make_app_icon().isNull() is False, "PyInstaller 模式可加载打包图标")
    check(window.log_panel.editor.objectName() == "LogView", "日志区带有供 QSS 识别的 objectName")
    qss = app.styleSheet()
    check("Consolas" in qss and "QPlainTextEdit#LogView" in qss, "浅色主题为日志区指定了等宽字体")
    check("QPushButton:hover" in qss and "QPushButton#PrimaryButton" in qss, "浅色主题定义了按钮悬停态与主按钮")
    check("border" in qss and "QListWidget" in qss, "浅色主题统一了列表框边框")
    check("QFrame#BentoCard" in qss and "border-radius: 20px" in qss,
          "浅色主题使用统一 M3 Bento 卡片表面与 20px 圆角")
    check("QPushButton#TonalButton" in qss and "QPushButton#ChipButton" in qss and "QLabel#PreviewSummary" in qss,
          "按钮层级、快捷筹码与预览状态均由语义样式统一控制")
    check("QCheckBox::indicator" in qss and "QRadioButton::indicator" in qss,
          "复选框与单选框使用统一的 Material 指示器尺寸")
    # 回归保护：用 QSS 样式化这两个子控件会让 Fusion 停止绘制箭头（实测箭头消失）
    window.split_tab.basis.setCurrentIndex(0)
    check("QSpinBox::up-button" not in qss and "QComboBox::drop-down" not in qss,
          "浅色主题不样式化微调框/下拉框子控件（保证箭头可见）")
    check(window.banner.objectName() == "Banner", "顶部说明条由主题统一着色（无内联样式）")
    check(f"PrismSheet v{APP_VERSION}" in window.windowTitle()
          and window.findChild(QLabel, "VersionBadge").text() == f"v{APP_VERSION}",
          "窗口标题与版本徽章包含统一版本号")
    check(window.log_panel.cancel_button.text() == "中止任务", "进度条旁提供「中止任务」按钮")
    check(window.rename_tab.table.horizontalHeader().sectionResizeMode(0) == QHeaderView.Interactive,
          "重命名预览列宽支持用户拖拽调整")
    check(apply_theme(app, "constructivist") == "constructivist", "可切换到 M3 深色 Bento 主题")
    check("border-radius: 20px" in app.styleSheet(), "深色主题与浅色主题统一 20px Bento 圆角")
    check(apply_theme(app, "dark") == "constructivist", "主题别名 dark 自动映射到深色主题")
    check(apply_theme(app, "不存在的主题") == "light", "未知主题名回退为浅色主题")


def test_material_control_primitives(app) -> None:
    print("\n=== Material 箭头与选择控件 ===")
    style = MaterialStyle(QStyleFactory.create("Fusion"))
    primitives = (
        (QStyle.PE_IndicatorArrowDown, QStyle.State_None, "下拉箭头"),
        (QStyle.PE_IndicatorSpinUp, QStyle.State_None, "微调向上箭头"),
        (QStyle.PE_IndicatorSpinDown, QStyle.State_None, "微调向下箭头"),
        (QStyle.PE_IndicatorCheckBox, QStyle.State_None, "未选中复选框"),
        (QStyle.PE_IndicatorCheckBox, QStyle.State_On, "Material 选中复选框"),
        (QStyle.PE_IndicatorRadioButton, QStyle.State_None, "未选中单选框"),
        (QStyle.PE_IndicatorRadioButton, QStyle.State_On, "Material 选中单选框"),
    )
    for primitive, control_state, name in primitives:
        image = QImage(40, 40, QImage.Format_ARGB32)
        image.fill(Qt.transparent)
        painter = QPainter(image)
        option = QStyleOption()
        option.rect = QRect(4, 4, 32, 32)
        option.state = QStyle.State_Enabled | control_state
        style.drawPrimitive(primitive, option, painter)
        painter.end()
        alpha_pixels = sum(
            1 for y in range(image.height()) for x in range(image.width())
            if image.pixelColor(x, y).alpha() > 0
        )
        check(alpha_pixels > 12, f"{name}由 MaterialStyle 实际绘制，不依赖原生三角或 QSS 图片")


def test_theme_toggle_and_narrow_log_controls(app, window) -> None:
    print("\n=== 主题切换入口 · 窄日志区防裁切 ===")
    check(window.theme_button.isVisible() and window.theme_button.text() == "深色主题",
          "顶部提供清晰可见的深色主题入口")
    window.log_panel.append("主题切换前的日志", "info")
    window.theme_button.click()
    app.processEvents()
    check(window._theme_name == "constructivist" and "QMainWindow, QDialog" in app.styleSheet(),
          "点击后实际切换到 M3 深色主题")
    check("#f4f6fa" in window.log_panel.editor.document().toHtml().lower(),
          "切换深色主题后已有日志同步改为浅色文字")
    check(user_settings().value("ui/theme") == "constructivist" and window.theme_button.text() == "浅色主题",
          "深色选择被保存且按钮提供返回浅色入口")
    window.theme_button.click()
    app.processEvents()
    check(window._theme_name == "light" and user_settings().value("ui/theme") == "light",
          "再次点击恢复浅色并同步保存")
    check("#181b24" in window.log_panel.editor.document().toHtml().lower(),
          "返回浅色主题后已有日志恢复深色文字")

    panel = LogPanel()
    panel.resize(560, 152)
    panel.show()
    app.processEvents()
    check(panel._controls_narrow is True and panel.height() == 192,
          "窄日志区自动切换为两行控制布局")
    check(panel.cancel_button.isVisible() and panel.clear_button.isVisible()
          and panel.cancel_button.geometry().right() < panel.width()
          and panel.clear_button.geometry().right() < panel.width(),
          "中止任务与清空日志按钮不被右侧裁切")
    panel.resize(900, 152)
    app.processEvents()
    check(panel._controls_narrow is False and panel.height() == 152,
          "日志区恢复宽屏单行紧凑布局")
    panel.set_collapsed(True)
    pump(app, lambda: panel.height() <= 52, timeout_ms=1000)
    check(panel.collapsed and panel.height() <= 52 and not panel.editor.isVisible(),
          "日志抽屉可折叠为紧凑状态栏")
    panel.set_collapsed(False)
    pump(app, lambda: panel.height() >= 150, timeout_ms=1000)
    check(not panel.collapsed and panel.editor.isVisible(),
          "日志抽屉可平滑重新展开")
    panel.close()
    del panel


def test_responsive_layout_and_theme_interactions(app, window) -> None:
    print("\n=== Bento 响应式布局 · 双主题 · 遮挡检查 ===")
    tabs = (("合并", window.merge_tab), ("拆分", window.split_tab),
            ("整表拆分", window.split_tab), ("重命名", window.rename_tab), ("比对", window.pages["compare"]),
            ("整理", window.pages["clean"]))
    for name, tab in tabs:
        check(tab.findChild(QScrollArea) is not None and hasattr(tab, "bento_grid"),
              f"{name}页使用复用 BentoGrid 与纵向滚动容器")
    check(window.log_panel.height() == 152, "日志区保持紧凑，优先保障操作区高度")

    def verify_cards(theme: str, scope: str, name: str, tab) -> None:
        grid = tab.bento_grid
        cards = [c for c in grid.findChildren(BentoCard) if c.parentWidget() is grid]
        check(len(cards) >= 3, f"{theme} {scope}：{name}页保留全部业务卡片")
        check(all(c.step_label is not None and c.step_label.isVisible() for c in cards),
              f"{theme} {scope}：{name}页显示统一的步骤编号徽章")
        check(all(
            abs(c.step_label.geometry().center().y() - c.title_label.geometry().center().y()) <= 2
            for c in cards if c.step_label is not None
        ), f"{theme} {scope}：{name}页步骤徽章与卡片标题水平对齐")
        check(all(c.height() >= c.minimumSizeHint().height() for c in cards),
              f"{theme} {scope}：{name}页卡片不被压扁")
        check(all(c.x() >= grid.MARGIN and c.geometry().right() <= grid.width() - grid.MARGIN + 1 for c in cards),
              f"{theme} {scope}：{name}页卡片保留投影留白且无横向裁切")
        check(all(
            not cards[left].geometry().intersects(cards[right].geometry())
            for left in range(len(cards)) for right in range(left + 1, len(cards))
        ), f"{theme} {scope}：{name}页卡片无重叠遮挡")
        actions_fit = True
        for card in cards:
            for ch in card.children():
                if hasattr(ch, "isVisible") and ch.isVisible():
                    g = ch.geometry()
                    if g.x() < 0 or g.y() < 0 or g.right() >= card.width() or g.bottom() >= card.height():
                        actions_fit = False
        check(actions_fit, f"{theme} {scope}：{name}页卡片内全部子控件无越界遮挡")
        if name == "重命名":
            table = tab.table
            used_width = sum(table.columnWidth(column) for column in range(table.columnCount()))
            check(used_width >= table.viewport().width() - 12,
                  f"{theme} {scope}：重命名预览表头铺满可用宽度")

    for theme in ("light", "constructivist"):
        apply_theme(app, theme)
        window.resize(1240, 860)
        for name, tab in tabs:
            if tab is window.split_tab:
                tab.basis.setCurrentIndex(int(name == "整表拆分"))
            window.tabs.setCurrentWidget(tab)
            app.processEvents()
            scroll = tab.findChild(QScrollArea)
            check(not tab.bento_grid.compact, f"{theme} 默认尺寸：{name}页使用双栏 Bento 网格")
            check(scroll.horizontalScrollBar().maximum() == 0 and scroll.verticalScrollBar().maximum() == 0,
                  f"{theme} 默认尺寸：{name}页无需页级滚动条")
            verify_cards(theme, "默认尺寸", name, tab)
        qss = app.styleSheet()
        check("QPushButton:hover" in qss and "QPushButton:pressed" in qss,
              f"{theme} 主题提供悬停与按下反馈")

        window.resize(980, 680)
        for name, tab in tabs:
            if tab is window.split_tab:
                tab.basis.setCurrentIndex(int(name == "整表拆分"))
            window.tabs.setCurrentWidget(tab)
            app.processEvents()
            check(tab.bento_grid.compact, f"{theme} 最小尺寸：{name}页自动重排为单列")
            scroll = tab.findChild(QScrollArea)
            check(scroll.horizontalScrollBar().maximum() == 0,
                  f"{theme} 最小尺寸：{name}页没有横向滚动或裁切")
            check(scroll.verticalScrollBar().maximum() > 0,
                  f"{theme} 最小尺寸：{name}页可通过纵向滚动访问完整内容")
            verify_cards(theme, "最小尺寸", name, tab)

    window.split_tab.basis.setCurrentIndex(0)
    check("QSpinBox::up-button" not in app.styleSheet() and "QComboBox::drop-down" not in app.styleSheet(),
          "两套主题保留原生按钮命中区，由 MaterialStyle 绘制箭头")
    apply_theme(app, "light")
    window.resize(1240, 860)
    window.tabs.setCurrentIndex(0)
    app.processEvents()


def test_merge_drop_and_thread(app, window, root) -> None:
    print("\n=== 合并 · 拖拽与后台线程 ===")
    merge = window.merge_tab
    simulate_drag_enter(merge.file_panel.list_widget, [root])
    check(merge.file_panel.list_widget.property("dragActive") is True, "拖入悬停时列表显示高亮反馈")
    merge.file_panel.list_widget.dragLeaveEvent(QDragLeaveEvent())
    check(merge.file_panel.list_widget.property("dragActive") is False, "拖出列表后高亮状态立即恢复")
    simulate_drop(merge.file_panel.list_widget, [root])  # 拖入整个文件夹
    check(len(merge.file_panel.files()) == 3, "拖入文件夹后自动扫描到 3 个 Excel")
    check(merge._output_path().endswith(".xlsx"), "自动给出默认保存目录与文件名")
    merge.output_name_edit.setText("年度结算汇总")
    merge.output_name_edit.textEdited.emit("年度结算汇总")
    check(merge._output_path().endswith("年度结算汇总.xlsx"), "自定义文件命名省略 .xlsx 时自动补全")

    # 混合类型与重复拖入
    junk = os.path.join(root, "说明.txt")
    with open(junk, "w", encoding="utf-8") as fh:
        fh.write("not excel")
    merge.file_panel.message.connect(lambda message, level: DIALOGS["messages"].append((level, message)))
    simulate_drop(merge.file_panel.list_widget, [junk])
    check(len(merge.file_panel.files()) == 3, "拖入非 Excel 文件不会进入列表")
    check(any("没有找到可处理的文件" in m for _l, m in DIALOGS["messages"]), "给出「没有找到可处理文件」的提示")
    simulate_drop(merge.file_panel.list_widget, [root, root])
    check(len(merge.file_panel.files()) == 3, "重复拖入同一文件夹不会产生重复项")

    # 移除后再次显式拖入该文件 → 应能重新加入
    removed = merge.file_panel.files()[0]
    merge.file_panel.list_widget.item(0).setSelected(True)
    merge.file_panel.remove_selected()
    check(len(merge.file_panel.files()) == 2, "移除选中后列表减少 1 个")
    simulate_drop(merge.file_panel.list_widget, [removed])
    check(len(merge.file_panel.files()) == 3, "被移除的文件可再次通过拖入重新加入")

    merge.header_spin.setValue(2)
    merge.keep_style_check.setChecked(True)
    merge._on_run()
    check(window.runner.busy is True, "任务启动后 runner 处于忙碌状态")
    check(merge.btn_run.isEnabled() is False, "执行期间按钮被禁用")
    check(window.log_panel.cancel_button.isEnabled() is True, "执行期间「中止任务」可用")

    check(wait_idle(app, window), "后台线程完成并回到主线程")
    output = merge._last_output
    check(os.path.exists(output) and os.path.basename(output) == "年度结算汇总.xlsx",
          "合并结果按用户输入的文件名生成")
    check(merge.btn_run.isEnabled() is True, "任务结束后按钮恢复可用")
    check(window.log_panel.cancel_button.isEnabled() is False, "任务结束后「中止任务」恢复禁用")
    check(merge.btn_open_result.isEnabled() is True, "合并完成后可一键打开输出目录")
    with mock.patch("ui.merge_tab.open_output_location") as open_location:
        merge.btn_open_result.click()
        check(open_location.call_count == 1 and open_location.call_args.args[0] == output,
              "打开目录按钮的信号槽参数正确")

    log_text = window.log_panel.editor.toPlainText()
    check("已输出" in log_text, "子线程日志通过信号回到主线程日志面板")


def test_merge_failure_restores_ui(app, window, root) -> None:
    print("\n=== 合并 · 任务失败后按钮可靠恢复 ===")
    merge = window.merge_tab
    merge.file_panel.clear()
    corrupt = os.path.join(root, "损坏的文件.xlsx")
    with open(corrupt, "wb") as fh:
        fh.write(b"this is not a real xlsx")
    simulate_drop(merge.file_panel.list_widget, [corrupt])
    check(merge.file_panel.files() == [corrupt], "损坏的 xlsx 也能加入列表（由执行阶段校验）")

    DIALOGS["critical"].clear()
    merge._on_run()
    check(wait_idle(app, window), "失败的任务同样会结束（不会卡在忙碌态）")
    check(merge.btn_run.isEnabled() is True, "任务抛异常后「开始合并」恢复可用")
    check(window.runner.busy is False, "runner 回到空闲状态")
    check(window.log_panel.progress_bar.value() == 0 and window.log_panel.progress_bar.format() == "就绪",
          "任务异常后进度条归零并恢复就绪")
    check(DIALOGS["critical"] and "失败" in DIALOGS["critical"][-1], f"弹出中文失败提示：{DIALOGS['critical'][-1][:40]}")
    check("Traceback" not in DIALOGS["critical"][-1], "弹窗里不出现英文堆栈")

    # 输出文件被占用
    target = os.path.join(root, "被占用的结果.xlsx")
    with open(target, "w", encoding="utf-8") as fh:
        fh.write("placeholder")
    merge.file_panel.clear()
    simulate_drop(merge.file_panel.list_widget, [os.path.join(root, "台账_A.xlsx")])
    merge.output_edit.setText(os.path.dirname(target))
    merge.output_name_edit.setText(os.path.basename(target))
    # 写出阶段遇到 PermissionError（目录无写入权限 / 文件被占用）
    # 注意：界面默认不覆盖已有文件，目标会被自动改名，所以这里模拟的是"替换到目标位置失败"
    DIALOGS["critical"].clear()
    with mock.patch("core.common.publish_output", side_effect=PermissionError(13, "denied", target)):
        merge._on_run()
        check(wait_idle(app, window), "写出失败的任务会结束")
    message = DIALOGS["critical"][-1] if DIALOGS["critical"] else ""
    check(LOCKED_HINT in message or NO_WRITE_HINT in message,
          f"写出失败时给出明确的中文权限提示：{message[:50]}")
    check("WinError" not in message and "Traceback" not in message, "提示里没有英文系统错误码与堆栈")
    check(merge.btn_run.isEnabled() is True, "写出失败后按钮恢复可用")


def test_cancel_restores_ui(app, window, root) -> None:
    print("\n=== 调度器 · 协作中止后恢复界面 ===")
    merge = window.merge_tab
    merge.file_panel.clear()
    simulate_drop(merge.file_panel.list_widget, [os.path.join(root, "台账_A.xlsx")])

    def cancellable_merge(_options, reporter=None):
        for _ in range(200):
            reporter.check_cancel()
            time.sleep(0.02)
        raise AssertionError("取消请求未生效")

    with mock.patch.object(merge_worker, "merge_files", cancellable_merge):
        merge._on_run()
        check(window.runner.busy is True, "可中止测试任务已启动")
        window.log_panel.cancel_button.click()
        check(window.log_panel.cancel_button.isEnabled() is False, "中止请求发出后按钮防止重复点击")
        check(wait_idle(app, window), "任务在循环检查点安全退出")
    check(merge.btn_run.isEnabled() is True, "中止后「开始合并」恢复可用")
    check(window.log_panel.cancel_button.text() == "中止任务", "中止按钮文字恢复")
    check(window.log_panel.progress_bar.value() == 0 and window.log_panel.progress_bar.format() == "就绪",
          "主动中止后进度条归零并恢复就绪")
    check("任务已取消" in window.log_panel.editor.toPlainText(), "日志明确记录任务已取消")


def test_ui_callback_exception(app, window, root) -> None:
    print("\n=== 调度器 · 界面回调抛异常不会卡死忙碌态 ===")
    from workers.merge_worker import MergeWorker
    from core.merger import MergeOptions

    def boom(_result):
        raise RuntimeError("callback bug")

    worker = MergeWorker(MergeOptions(files=[os.path.join(root, "台账_A.xlsx")],
                                     output_path=os.path.join(root, "out", "cb.xlsx"), header_row=2))
    check(window.runner.start(worker, on_success=boom) is True, "任务可以启动")
    check(wait_idle(app, window), "回调抛异常后任务仍被收尾")
    check("界面回调异常" in window.log_panel.editor.toPlainText(), "回调异常被记录到日志")
    check(window.merge_tab.btn_run.isEnabled() is True, "按钮恢复可用")


def test_split_linkage(app, window, root) -> None:
    print("\n=== 拆分 · Sheet/列联动 ===")
    split_tab = window.split_tab
    sales = os.path.join(root, "销售明细.xlsx")
    ledger = os.path.join(root, "台账_A.xlsx")
    simulate_drop(split_tab.file_picker, [sales])
    check(split_tab.file_picker.file_path == sales, "拖入文件被接收")
    check(pump(app, lambda: split_tab.sheet_combo.count() > 0), "Sheet 下拉框自动填充")
    check(split_tab.sheet_combo.itemText(0) == "销售明细", "Sheet 名称正确")

    # 表头在第 2 行（第 1 行是合并的大标题）→ 改表头行应触发重新读取列名
    split_tab.header_spin.setValue(2)
    check(pump(app, lambda: "区域" in _combo_items(split_tab.column_combo)), "拆分依据列下拉框自动填充")
    columns = _combo_items(split_tab.column_combo)
    check("区域" in columns, f"列名正确：{columns}")
    split_tab.header_spin.setValue(999)
    check(not split_tab.btn_run.isEnabled(), "表头重新扫描时禁止复用旧列名执行")
    check(pump(app, lambda: not split_tab.scan_runner.busy), "空表头扫描结束")
    check(not split_tab.btn_run.isEnabled() and not split_tab.column_combo.count(), "空表头清空旧列")
    split_tab.header_spin.setValue(2)
    check(pump(app, lambda: split_tab.btn_run.isEnabled()), "恢复正确表头后重新允许拆分")

    # 快速连续更换文件：新文件的扫描不应被上一份文件的扫描挡住
    split_tab.file_picker.set_file(sales)
    split_tab.file_picker.set_file(ledger)
    check(pump(app, lambda: split_tab.sheet_combo.count() > 0 and split_tab.sheet_combo.itemText(0) == "台账",
               timeout_ms=8000), "快速换文件后显示的是最后一份文件的 Sheet")

    split_tab.file_picker.set_file(sales)
    check(pump(app, lambda: split_tab.sheet_combo.itemText(0) == "销售明细"), "重新选回销售明细")
    check(pump(app, lambda: "区域" in _combo_items(split_tab.column_combo)), "换回文件后列名重新回填")
    split_tab.column_combo.setCurrentText("区域")
    split_tab.radio_files.setChecked(True)
    split_tab.keep_style_check.setChecked(True)
    DIALOGS["warning"].clear()
    DIALOGS["critical"].clear()
    split_tab._on_run()
    check(not DIALOGS["warning"], f"参数齐全时点击开始不会弹出参数提示：{DIALOGS['warning']}")
    check(wait_idle(app, window), "拆分任务完成")
    check(not DIALOGS["critical"], f"拆分没有报错：{DIALOGS['critical']}")
    out_dir = split_tab.dir_edit.text()
    check(os.path.isdir(out_dir), "拆分输出目录已创建")
    check(len(os.listdir(out_dir)) == 4, f"拆出 4 个文件（实际 {os.listdir(out_dir)}）")
    check(split_tab.btn_open_result.isEnabled() is True, "拆分完成后可一键打开输出目录")
    with mock.patch("ui.split_tab.open_output_location") as open_location:
        split_tab.btn_open_result.click()
        check(open_location.call_count == 1 and open_location.call_args.args[0] == split_tab._last_output,
              "拆分页打开目录按钮的信号槽参数正确")


    split_tab.radio_sheets.setChecked(True)
    split_tab.basis.setCurrentIndex(1)
    check(pump(app, lambda: split_tab.sheet_list.count() > 0), "整表模式加载勾选列表")
    check(split_tab.column_combo.isHidden() and split_tab.dir_edit.isEnabled()
          and split_tab.file_edit.isHidden(), "整表模式隐藏按列参数及工作簿输出")
    split_tab._select_sheets(False)
    check(not split_tab.btn_run.isEnabled(), "没有勾选工作表时禁止执行")
    split_tab.sheet_list.item(0).setCheckState(Qt.Checked)
    check(split_tab._collect_options().selected_sheets == ["销售明细"], "收集用户实际勾选的表名")
    split_tab.dir_edit.setText(os.path.join(root, "整表导出"))
    split_tab.btn_run.click()
    check(wait_idle(app, window) and not DIALOGS["critical"], "整表拆分后台执行成功")
    check(os.path.isfile(os.path.join(root, "整表导出", "销售明细.xlsx")), "工作表名用于独立文件命名")
    split_tab.dir_edit.setText(out_dir)
    split_tab.basis.setCurrentIndex(0)
    check(pump(app, lambda: "区域" in _combo_items(split_tab.column_combo))
          and split_tab.file_edit.isEnabled(), "切回按列模式恢复列扫描与原输出方式")
    split_tab.radio_files.setChecked(True)
    split_tab.save_settings()


def test_stale_scan_failure_is_ignored(app, window, root) -> None:
    print("\n=== 拆分 · 过期扫描错误不打断新文件 ===")
    split_tab = window.split_tab
    sales = os.path.join(root, "销售明细.xlsx")
    stale = os.path.join(root, "已删除的旧文件.xlsx")
    original = split_worker.read_sheet_names

    def fail_stale(path):
        if path == stale:
            raise ExcelFileError("旧文件读取错误")
        return original(path)

    DIALOGS["critical"].clear()
    with mock.patch.object(split_worker, "read_sheet_names", side_effect=fail_stale):
        split_tab.file_picker.set_file(stale)
        split_tab.file_picker.set_file(sales)
        check(pump(app, lambda: not split_tab.scan_runner.busy), "新旧文件的扫描任务均已结束")
    check(not DIALOGS["critical"], f"旧文件的迟到错误不再弹窗：{DIALOGS['critical']}")
    check(split_tab.sheet_combo.currentText() == "销售明细", "过期错误不影响新文件的 Sheet 回填")

    with mock.patch.object(split_worker, "read_sheet_names", side_effect=fail_stale):
        split_tab.file_picker.set_file(stale)
        check(pump(app, lambda: not split_tab.scan_runner.busy), "当前文件的失败扫描已结束")
    check(DIALOGS["critical"] and "旧文件读取错误" in DIALOGS["critical"][-1],
          "当前文件确实失败时仍保留明确错误提示")
    split_tab.file_picker.set_file(sales)
    pump(app, lambda: not split_tab.scan_runner.busy)
    sheet_token = split_tab._sheet_scan_token
    header_token = split_tab._detect_token
    split_tab.file_picker.clear_file()
    split_tab._on_sheets_loaded(["过期工作表"], sheet_token)
    split_tab._on_header_detected((9, ["过期表头"]), header_token)
    check(split_tab.sheet_combo.count() == 0 and split_tab.column_combo.count() == 0,
          "清空文件后忽略旧的工作表和表头识别结果")
    split_tab.file_picker.set_file(sales)
    pump(app, lambda: not split_tab.scan_runner.busy)


def test_scan_does_not_reset_progress(app, window, root) -> None:
    print("\n=== 调度器 · 扫描任务不干扰主任务进度条 ===")
    original = merge_worker.merge_files

    def slow_merge(options, reporter=None):
        time.sleep(0.8)
        return original(options, reporter)

    merge = window.merge_tab
    merge.file_panel.clear()
    simulate_drop(merge.file_panel.list_widget, [os.path.join(root, "台账_A.xlsx")])
    with mock.patch.object(merge_worker, "merge_files", slow_merge):
        merge._on_run()
        check(window.runner.busy is True, "慢任务已启动")
        window.log_panel.set_progress(3, 10)
        check("30%" in window.log_panel.progress_bar.format(), "进度条显示 30%")
        window.split_tab.file_picker.fileChanged.emit(window.split_tab.file_picker.file_path)  # 触发一次扫描
        check(pump(app, lambda: not window.split_tab.scan_runner.busy, timeout_ms=8000), "扫描任务已结束")
        check("30%" in window.log_panel.progress_bar.format(), "扫描结束后主任务的进度条没有被重置")
        check(wait_idle(app, window), "主任务完成")
        check(window.split_tab.column_combo.count() > 0 and window.split_tab.column_combo.isEnabled(),
              "合并期间完成的工作表扫描仍会读取拆分列并在空闲后启用")
    check(window.log_panel.progress_bar.format() == "就绪", "主任务结束后进度条回到「就绪」")


def test_rename_flow(app, window, root) -> None:
    print("\n=== 重命名 · 预览、冲突拦截与执行后列表刷新 ===")
    rename_tab = window.rename_tab
    work = os.path.join(root, "rename")
    os.makedirs(work, exist_ok=True)
    for name in ("报告A.xlsx", "报告B.xlsx"):
        with open(os.path.join(work, name), "w", encoding="utf-8") as fh:
            fh.write(name)

    simulate_drop(rename_tab.file_panel.list_widget, [work])
    check(len(rename_tab.file_panel.files()) == 2, "拖入文件夹收集到 2 个文件")

    rename_tab.prefix_edit.setText("2026_")
    check(rename_tab.btn_execute.isEnabled() is False, "未预览前禁止执行")

    rename_tab._on_preview()
    check(wait_idle(app, window), "预览任务完成")
    check(rename_tab.table.rowCount() == 2, "预览表 2 行")
    check(rename_tab.table.item(0, 1).text() == "2026_报告A.xlsx", "预览新文件名正确")
    check(rename_tab.btn_execute.isEnabled() is True, "无冲突时允许执行")

    # 正则语法错误：输入 "[" 不应闪退，给出中文提示
    rename_tab.find_edit.setText("[")
    rename_tab.regex_check.setChecked(True)
    rename_tab._on_preview()
    check(wait_idle(app, window), "正则错误的预览任务结束")
    check(DIALOGS["critical"] and "正则" in DIALOGS["critical"][-1], f"输入「[」给出中文提示：{DIALOGS['critical'][-1][:40]}")
    check(rename_tab.btn_execute.isEnabled() is False, "规则错误时执行按钮禁用")

    # 制造冲突：正则把两个文件压成同名
    rename_tab.find_edit.setText("报告.")
    rename_tab.replace_edit.setText("同名")
    rename_tab._on_preview()
    check(wait_idle(app, window), "冲突预览完成")
    check(rename_tab.btn_execute.isEnabled() is False, "存在冲突时执行按钮被禁用")
    status_text = rename_tab.table.item(0, 2).text()
    check(status_text == "重名冲突", f"状态列提示冲突（实际 {status_text}）")
    check(rename_tab.table.item(0, 0).background().color().name().upper() == "#C8102E", "冲突行标红")
    check(rename_tab.summary_label.property("state") == "danger", "冲突摘要同步显示危险状态反馈")

    # 修正规则后执行：列表应刷新为新文件名
    rename_tab.find_edit.setText("")
    rename_tab.replace_edit.setText("")
    rename_tab.regex_check.setChecked(False)
    rename_tab._on_preview()
    check(wait_idle(app, window), "可执行预览完成")
    check(rename_tab.summary_label.property("state") == "success", "无冲突摘要同步显示成功状态反馈")
    rename_tab._on_execute()
    check(wait_idle(app, window), "重命名执行完成")
    names = sorted(os.listdir(work))
    check(names == ["2026_报告A.xlsx", "2026_报告B.xlsx"], f"磁盘文件已改名：{names}")
    listed = sorted(os.path.basename(p) for p in rename_tab.file_panel.files())
    check(listed == names, f"执行后文件列表刷新为新文件名：{listed}")
    # 刷新后的列表可直接再次预览，不会报"文件不存在"
    DIALOGS["critical"].clear()
    rename_tab._on_preview()
    check(wait_idle(app, window), "基于刷新后的列表再次预览成功")
    check(not DIALOGS["critical"], "再次预览没有出现「文件不存在」错误")


def test_preferences_restored(app) -> None:
    print("\n=== 用户习惯 · 关闭后恢复 ===")
    window = MainWindow()
    check(window.merge_tab.keep_style_check.isChecked() is True, "恢复合并页常用勾选状态")
    check(window.split_tab.keep_style_check.isChecked() is True, "恢复拆分页常用勾选状态")
    check(window.rename_tab.prefix_edit.text() == "2026_", "恢复重命名规则")
    check(bool(window.merge_tab.output_edit.text().strip()), "恢复上次合并保存目录")
    check(bool(window.merge_tab.output_name_edit.text().strip()), "恢复上次合并文件命名")
    check(bool(window.split_tab.dir_edit.text().strip()), "恢复上次拆分输出目录")
    check(window.close(), "恢复设置后的窗口可以正常关闭")
    del window

    settings = user_settings()
    settings.setValue("merge/output_path", "C:/旧配置/年度汇总.xlsx")
    settings.remove("merge/output_dir")
    settings.remove("merge/output_name")
    legacy = MainWindow()
    check(legacy.merge_tab.output_edit.text() == "C:/旧配置", "旧版完整输出路径自动迁移为保存目录")
    check(legacy.merge_tab.output_name_edit.text() == "年度汇总.xlsx", "旧版完整输出路径自动迁移为文件命名")
    legacy.close()
    del legacy


def test_close_waits_for_scan_thread(app, root) -> None:
    print("\n=== 生命周期 · 扫描线程运行中关闭窗口 ===")
    original = split_worker.read_sheet_names

    def slow_scan(path):
        time.sleep(1.2)
        return original(path)

    window = MainWindow()
    window.show()
    with mock.patch.object(split_worker, "read_sheet_names", slow_scan):
        window.split_tab.file_picker.set_file(os.path.join(root, "销售明细.xlsx"))
        check(pump(app, lambda: window.split_tab.scan_runner.busy), "扫描线程已启动")
        check(window.split_tab.scan_runner.any_running() is True, "扫描线程确实在运行")
        started = time.time()
        window.close()
        elapsed = time.time() - started
    check(elapsed >= 0.8, f"关闭窗口时等待了扫描线程退出（耗时 {elapsed:.2f}s）")
    check(window.split_tab.scan_runner.any_running() is False, "关闭后没有仍在运行的扫描线程")
    check(window.split_tab.scan_runner.wait(1) is True, "所有线程均已结束")
    with mock.patch.object(window.split_tab, "_on_sheets_loaded") as loaded:
        app.processEvents()
        check(not loaded.called and not window.split_tab.scan_runner.busy,
              "关闭后丢弃迟到的扫描结果，不再触发下一轮读取")
    del window


def test_motion_and_new_ux_interactions(app, root) -> None:
    print("\n=== M3 动效 · 便捷输入与增强功能 ===")
    window = MainWindow()
    window.show()
    app.processEvents()

    # 1) 分段胶囊导航指示器滑入动画 + 按钮涟漪 + 卡片悬停抬升
    bar = window.tabs.tabBar()
    start_x = bar._ind_x
    window.tabs.setCurrentIndex(1)
    check(pump(app, lambda: abs(bar._ind_x - start_x) > 10, timeout_ms=1000),
          "分段胶囊导航切换时滑动指示器产生位移")
    window.tabs.setCurrentIndex(0)
    pump(app, lambda: abs(bar._ind_x - start_x) < 2, timeout_ms=1000)

    btn = window.merge_tab.btn_run
    check(isinstance(btn, MaterialButton), "主按钮使用 MaterialButton 支持涟漪反馈")
    press_ev = QMouseEvent(
        QEvent.MouseButtonPress,
        QPointF(12, 12),
        QPointF(12, 12),
        Qt.LeftButton,
        Qt.LeftButton,
        Qt.NoModifier,
    )
    btn.mousePressEvent(press_ev)
    check(btn._ripple_alpha > 0.0, "鼠标按下时触发 Material 涟漪扩散动画")

    card = window.merge_tab.file_panel
    QApplication.sendEvent(card, QEvent(QEvent.Enter))
    check(card.property("hovered") is True, "鼠标悬停卡片触发海拔抬升状态")
    QApplication.sendEvent(card, QEvent(QEvent.Leave))
    check(card.property("hovered") is False, "鼠标离开卡片恢复默认投影")

    # 2) 文件列表排序 / 上移下移 / 关键字筛选 + 合并页自动识别表头 & 快捷命名筹码
    ledger_a = os.path.join(root, "台账_A.xlsx")
    ledger_b = os.path.join(root, "台账_B.xlsx")
    sales = os.path.join(root, "销售明细.xlsx")
    merge = window.merge_tab
    merge.file_panel.set_files([ledger_a, ledger_b])
    merge.file_panel.sort_files("name_desc")
    check([os.path.basename(p) for p in merge.file_panel.files()] == ["台账_B.xlsx", "台账_A.xlsx"],
          "文件列表支持降序排列")
    merge.file_panel.list_widget.item(1).setSelected(True)
    merge.file_panel.move_selected(-1)
    check([os.path.basename(p) for p in merge.file_panel.files()] == ["台账_A.xlsx", "台账_B.xlsx"],
          "选中文件支持上移调整顺序")
    merge.file_panel.filter_edit.setText("台账_B")
    app.processEvents()
    check(merge.file_panel.list_widget.item(0).isHidden() is True
          and merge.file_panel.list_widget.item(1).isHidden() is False
          and len(merge.file_panel.files()) == 2,
          "文件名快速过滤仅隐藏显示项而不丢失列表中的待处理文件")
    check("隐藏的 1 个文件" in merge.file_panel.filter_notice(), "过滤时执行提示包含隐藏数量")
    merge.file_panel.filter_edit.clear()
    check(not merge.file_panel.filter_notice(), "清除搜索后无隐藏文件提示")

    stale_detection = merge._detect_token
    merge.header_spin.setValue(3)
    merge._on_header_detected((9, ["旧列"]), stale_detection)
    check(merge.header_spin.value() == 3, "合并页手动选择表头后旧探测结果失效")
    merge.header_spin.setValue(1)
    merge._on_detect_header()
    check(pump(app, lambda: merge.header_spin.value() == 2, timeout_ms=5000),
          "合并页「自动识别」准确探测出第 2 行为表头")
    merge.output_edit.setText(root)
    merge.chip_folder.click()
    check(merge.output_name_edit.text().endswith("_合并.xlsx"), "快捷筹码「用目录名」正确生成文件名")

    # 3) 拆分页：自动识别表头 + 实时分组预览
    window.tabs.setCurrentIndex(1)
    app.processEvents()
    split_tab = window.split_tab
    split_tab.header_spin.setValue(1)
    split_tab.file_picker.set_file(sales)
    check(pump(app, lambda: split_tab.sheet_combo.count() > 0), "拆分页加载 Sheet")
    stale_column_token = split_tab._column_scan_token
    split_tab._on_detect_header()
    check(pump(app, lambda: split_tab.header_spin.value() == 2 and "区域" in _combo_items(split_tab.column_combo), timeout_ms=6000),
          "拆分页「自动识别」正确定位表头并回填列名")
    split_tab._on_columns_loaded(["过期列名"], stale_column_token)
    check("区域" in _combo_items(split_tab.column_combo), "自动识别结果不会被旧表头扫描覆盖")
    split_tab.column_combo.setCurrentText("区域")
    check(pump(app, lambda: "预计" in split_tab.split_preview_label.text() and "浦东新区" in split_tab.split_preview_label.text(), timeout_ms=6000),
          f"拆分页实时预览分组分布：{split_tab.split_preview_label.text()}")

    # 4) 重命名页：快捷筹码 / 大小写 / 实时预览 / 一键撤销
    window.tabs.setCurrentIndex(2)
    app.processEvents()
    rn = window.rename_tab
    undo_dir = os.path.join(root, "undo_ux")
    os.makedirs(undo_dir, exist_ok=True)
    for fname in ("Alpha.xlsx", "Beta.xlsx"):
        with open(os.path.join(undo_dir, fname), "w", encoding="utf-8") as fh:
            fh.write(fname)
    rn.file_panel.set_files([os.path.join(undo_dir, "Alpha.xlsx"), os.path.join(undo_dir, "Beta.xlsx")])
    rn.chip_reset.click()
    rn.live_preview_check.setChecked(True)
    rn.prefix_edit.setText("2026_")
    rn.case_combo.setCurrentIndex(rn.case_combo.findData("lower"))
    check(pump(app, lambda: rn.table.rowCount() == 2 and rn.btn_execute.isEnabled(), timeout_ms=6000),
          "开启实时预览后修改规则自动生成安全预览")
    check(rn.table.item(0, 1).text() == "2026_alpha.xlsx", "大小写转换与前缀组合预览正确")
    rn._on_execute()
    check(wait_idle(app, window), "重命名执行完成")
    check(rn.btn_undo.isEnabled() is True, "重命名完成后启用「撤销上次」按钮")
    extra = os.path.join(undo_dir, "新增.xlsx")
    with open(extra, "wb") as fh:
        fh.write(b"test")
    rn.file_panel.set_files([extra, *rn.file_panel.files()])
    rn._on_undo()
    check(wait_idle(app, window), "一键撤销完成")
    check(sorted(os.listdir(undo_dir)) == ["Alpha.xlsx", "Beta.xlsx", "新增.xlsx"], "撤销后磁盘文件名完整还原")
    check([os.path.basename(p) for p in rn.file_panel.files()] == ["新增.xlsx", "Alpha.xlsx", "Beta.xlsx"],
          "撤销保留后来加入的文件及列表顺序")
    check(rn.btn_undo.isEnabled() is False, "撤销后禁用「撤销上次」防止重复撤销")

    window.runner.shutdown(3000)
    window.split_tab.shutdown_scans(3000)
    window.merge_tab.shutdown_scans(3000)
    window.close()
    del window


def test_workspace_extension(app) -> None:
    """只在测试中注册额外页面，验证主窗口不依赖工具数量或顺序。"""
    class ProbePage(WorkspacePage):
        def receive_paths(self, paths):
            self.received = paths

        def save_settings(self):
            self.saved = True

        def shutdown_scans(self, msecs=3000):
            self.stopped = True
            return super().shutdown_scans(msecs)

    extra = tuple(PageSpec(f"probe{i}", f"临时测试页面{i}", ProbePage, "仅测试") for i in range(12))
    for invalid in ((), PAGES + PAGES[:1], PAGES + (PageSpec("other", "重复键", ProbePage, "", 1),)):
        try:
            validate_pages(invalid)
        except ValueError:
            check(True, "空清单、重复标识或重复快捷键会在创建页面之前被拒绝")
        else:
            raise AssertionError("无效页面清单未被拦截")

    window = MainWindow(pages=extra + PAGES[::-1])
    window.resize(980, 680)
    window.show()
    app.processEvents()
    try:
        nav = window.tabs._navigation
        scroll = nav.horizontalScrollBar()
        check(window.width() == 980 and scroll.isVisible(), "17 个页面仅导航行滚动，主窗口不被撑宽")
        shortcut = next(s for s in window.findChildren(QShortcut) if s.key().toString() == "Ctrl+1")
        shortcut.activated.emit()
        app.processEvents()
        check(window.tabs.currentWidget() is window.merge_tab and scroll.value() == scroll.maximum(),
              "调换页面顺序后 Ctrl+1 仍定位到合并，末端标签完整可见")
        first = window.pages["probe0"]
        window.tabs.setCurrentWidget(first)
        check(scroll.value() == 0, "切回首项时导航自动回到起点")
        window.tabs.setFocus()
        with mock.patch("ui.main_window.extract_clipboard_paths", return_value=["sample.xlsx"]):
            window._paste_paths_to_active_tab()
        check(first.received == ["sample.xlsx"], "粘贴交给新注册的当前页面")
        window._on_busy_changed(True)
        check(not first.isEnabled(), "新页面跟随全局忙碌态禁用")
        window._on_busy_changed(False)
        check(first.isEnabled(), "新页面随任务结束恢复")
        for index in range(window.tabs.count()):
            nav.bar.setTabText(index, "短")
        window.resize(nav.bar.sizeHint().width() + 90, 860)
        app.processEvents()
        check(not scroll.isVisible() and nav.height() == nav.bar.height(), "标签缩短且宽度足够时收回滚动条高度")
        grid = first.bento_grid
        grid.add_card(BentoCard("位置检查"), 0, 0, 6, 2)
        for position in ((1, 5, 2), (2, 11, 2)):
            try:
                grid.add_card(BentoCard("无效位置"), *position)
            except ValueError:
                check(True, "网格拒绝跨行重叠及越界的卡片")
            else:
                raise AssertionError("错误卡片位置未被拦截")
    finally:
        window.close()
    check(all(p.stopped and p.saved for p in window.pages.values() if isinstance(p, ProbePage)),
          "所有新增页面都参与关闭检查和配置保存")


def test_compare(app, window, root):
    import openpyxl
    tab = window.pages["compare"]
    shortcut = next(s for s in window.findChildren(QShortcut) if s.key().toString() == "Ctrl+4")
    shortcut.activated.emit()
    check(window.tabs.currentWidget() is tab, "Ctrl+4 打开两表比对")
    files = []
    for name, value in (("原表", 10), ("新表", 20)):
        book = openpyxl.Workbook()
        book.active.append(["标题"])
        book.active.append(["编号", "地区", "金额"])
        book.active.append(["0001", "上海", value])
        files.append(os.path.join(root, name + ".xlsx"))
        book.save(files[-1])
        book.close()
    tab.receive_paths(files)
    tab.old.header.setValue(2)
    tab.new.header.setValue(2)
    check(pump(app, lambda: tab.keys.count() == 3), "两侧表头独立扫描并提取同名列")
    check(not tab.run_button.isEnabled(), "未选关键字段不能执行")
    for i in (0, 1):
        tab.keys.item(i).setCheckState(Qt.Checked)
    check(tab._options().fields == ("金额",), "组合键自动排除在比对字段之外")
    tab._check_all(Qt.Unchecked)
    check(not tab._options().fields, "取消全部字段可只看增删")
    tab._check_all(Qt.Checked)
    tab.run_button.click()
    check(wait_idle(app, window) and os.path.isfile(tab.last_path), "比对任务后台生成报告")
    book = openpyxl.load_workbook(tab.last_path)
    check(list(book["变更"].values)[1] == ("0001", "上海", 3, 3, "金额", 10, 20), "比对报告保留行号及原值新值")
    book.close()
    tab.old.picker.set_file(files[0])
    tab.old.picker.clear_file()
    check(pump(app, lambda: not tab.scan_runner.busy) and not tab.keys.count()
          and not tab.run_button.isEnabled(), "清空文件后丢弃过期扫描结果")
    window.tabs.setCurrentIndex(0)


def test_clean(app, window, root):
    import openpyxl
    from ui.clean_tab import ColumnDialog

    tab = window.pages["clean"]
    next(s for s in window.findChildren(QShortcut) if s.key().toString() == "Ctrl+5").activated.emit()
    check(window.tabs.currentWidget() is tab, "Ctrl+5 打开数据整理")
    path = os.path.join(root, "清理测试.xlsx")
    book = openpyxl.Workbook()
    ws = book.active
    ws.append(["项目名称", "预算价", "日期", "编号"])
    ws.append([" 甲 乙\n丙 ", "1,000.12", "2024年2月29日", "001"])
    book.create_sheet("附表").append(["不处理"])
    book.save(path)
    book.close()
    tab.receive_paths([path])
    check(not tab.run_button.isEnabled(), "扫描中禁止执行")
    check(pump(app, lambda: tab.run_button.isEnabled()), "整理完成首次扫描")
    check("数字 1 列" in tab.summary.text() and "日期 1 列" in tab.summary.text(), "自动识别金额日期")
    check(tab.sheet.count() == 4, "支持选择同名表、首表与全部工作表")
    dialog = ColumnDialog(tab)
    dialog.show()
    app.processEvents()
    dialog.space.setCurrentIndex(dialog.space.findData("all"))
    dialog.line.setCurrentIndex(dialog.line.findData("space"))
    check(dialog.after.text() == "甲乙·丙", "空格及换行调整实时预览")
    dialog.table.setCurrentCell(1, 0)
    check(dialog.after.text() == "1,000.12", "金额预览")
    dialog.table.setCurrentCell(2, 0)
    check(dialog.after.text() == "2024-02-29", "日期预览")
    tab.rules = dialog.rules
    dialog.close()
    tab.directory.setText(root)
    tab.run_button.click()
    check(wait_idle(app, window) and os.path.isfile(tab.last_path), "后台整理完成")
    book = openpyxl.load_workbook(tab.last_path)
    check(book.active["A2"].value == "甲乙 丙" and book.active["B2"].value == 1000.12
          and book.active["C2"].is_date and book.active["D2"].value == "001", "输出符合按列规则")
    book.close()
    tab.sheet.setCurrentIndex(1)
    check(pump(app, lambda: bool(tab.plans)) and len(tab.plans[0].sheets) == 2, "扫描全部工作表")
    tab.header.setValue(2)
    tab.file_panel.clear()
    check(not tab.run_button.isEnabled() and not tab.rules and not tab.plans, "清空时取消过期扫描与规则")
    book = openpyxl.Workbook()
    book.create_sheet("有效表").append(["金额"])
    book.save(path)
    book.close()
    tab.header.setValue(0)
    tab.receive_paths([path])
    check(pump(app, lambda: tab.sheet.count() == 4) and not tab.run_button.isEnabled(),
          "首表为空时仍列出可切换的工作表")
    tab.sheet.setCurrentIndex(tab.sheet.findData("有效表"))
    check(pump(app, lambda: tab.run_button.isEnabled()), "切换至有效表后恢复")
    tab.file_panel.clear()
    window.tabs.setCurrentIndex(0)


def main() -> int:
    stub_dialogs()
    # 必须在 QApplication 之前设置；否则 Qt 可能已初始化 QSettings，
    # Windows 上会继续使用注册表，读写真实用户配置并恢复旧测试的输出路径。
    root = tempfile.mkdtemp(prefix="prismsheet_ui_", dir=temp_base_dir())
    QSettings.setDefaultFormat(QSettings.IniFormat)
    QSettings.setPath(QSettings.IniFormat, QSettings.UserScope, root)

    app = QApplication(sys.argv)
    # Windows 的 offscreen 平台默认可能没有任何字体；显式加载微软雅黑，
    # 让布局测量和截图使用真实中文字形，避免方框与错误的尺寸断言。
    if not QFontDatabase.families() and os.path.isfile("C:/Windows/Fonts/msyh.ttc"):
        QFontDatabase.addApplicationFont("C:/Windows/Fonts/msyh.ttc")
    theme = apply_theme(app)
    print(f"主题：{theme}")
    print(f"测试工作目录：{root}")
    ledger_a = os.path.join(root, "台账_A.xlsx")
    ledger_b = os.path.join(root, "台账_B.xlsx")
    sales = os.path.join(root, "销售明细.xlsx")
    make_ledger(ledger_a, "第一批", [["GC-001", "工程一", "管网", 100.0, "2026-03-15"]])
    make_ledger(ledger_b, "第二批", [["GC-002", "工程二", "管网", 200.0, "2026-04-02"]])
    make_sales(sales)

    # PySide6 会将槽异常交给 sys.excepthook，普通 try/except 捕获不到。
    slot_errors = []
    previous_hook = sys.excepthook

    def record_slot_error(kind, value, tb):
        slot_errors.append("".join(traceback.format_exception(kind, value, tb)))

    sys.excepthook = record_slot_error
    window = None
    try:
        window = MainWindow()
        window.show()
        test_window_and_theme(app, window)
        test_material_control_primitives(app)
        test_theme_toggle_and_narrow_log_controls(app, window)
        test_responsive_layout_and_theme_interactions(app, window)
        test_merge_drop_and_thread(app, window, root)
        test_merge_failure_restores_ui(app, window, root)
        test_cancel_restores_ui(app, window, root)
        test_ui_callback_exception(app, window, root)
        test_split_linkage(app, window, root)
        test_stale_scan_failure_is_ignored(app, window, root)
        test_scan_does_not_reset_progress(app, window, root)
        test_rename_flow(app, window, root)
        test_compare(app, window, root)
        test_clean(app, window, root)

        # 正常关闭：没有任务时立即返回
        check(window.close(), "空闲状态下可以正常关闭窗口")
        del window
        window = None

        test_preferences_restored(app)
        test_close_waits_for_scan_thread(app, root)
        test_motion_and_new_ux_interactions(app, root)
        test_workspace_extension(app)
        app.processEvents()
        if slot_errors:
            raise AssertionError("Qt 槽回调发生未处理异常\n" + "\n".join(slot_errors))
        print(f"\n全部通过：{PASSED} 项断言")
        return 0
    except AssertionError as exc:
        print(f"\n[FAIL] {exc}")
        return 1
    except Exception:  # noqa: BLE001
        print(f"\n[ERROR]\n{traceback.format_exc()}")
        return 1
    finally:
        sys.excepthook = previous_hook
        if window is not None:
            with mock.patch.object(QMessageBox, "question", staticmethod(lambda *a, **k: QMessageBox.Yes)):
                window.runner.shutdown(5000)
                window.split_tab.shutdown_scans(3000)
                window.merge_tab.shutdown_scans(3000)
            window.close()
            app.processEvents()
        for attempt in range(6):
            if remove_tree(root):
                break
            app.processEvents()
            time.sleep(0.3)
        if os.path.exists(root):
            print(f"提示：临时目录被占用未能清理，可手动删除：{root}")


if __name__ == "__main__":
    raise SystemExit(main())

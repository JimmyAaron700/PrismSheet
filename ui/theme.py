# -*- coding: utf-8 -*-
"""PrismSheet 的语义化设计令牌与 QSS 主题。

默认主题为 Material 风格的浅色 Bento 界面；``constructivist`` 保留原有设置键，
提供高对比深色与硬边阴影。两套主题共享同一套组件规则，仅替换色彩、圆角、
边框和阴影令牌，避免重复维护样式。
"""

from __future__ import annotations

import os
import sys
from pathlib import Path
from typing import Dict, Optional

from PySide6.QtCore import QRectF, Qt
from PySide6.QtGui import (
    QColor,
    QFont,
    QIcon,
    QImage,
    QPalette,
    QPainter,
    QPainterPath,
    QPen,
    QPixmap,
)
from PySide6.QtWidgets import QApplication, QProxyStyle, QStyle, QStyleFactory

RED = "#C8102E"
GREY_TEXT = "#6B6B6B"
WHITE = "#FFFFFF"
ACCENT_DARK = "#A50D26"

MONO_FONT = '"Cascadia Mono", "Consolas", "JetBrains Mono", "Courier New", monospace'
UI_FONT = '"Microsoft YaHei UI", "Microsoft YaHei", "Segoe UI", "SimSun", sans-serif'

# 旧常量名保留给日志、拖拽绘制等代码使用；新组件统一从语义令牌生成 QSS。
L_BG = "#F2F4F8"
L_SURFACE = "#FFFFFF"
L_LINE = "#E0E5F0"
L_LINE_STRONG = "#C6CEDA"
L_TEXT = "#181B24"
L_TEXT_MUTED = "#5E6577"
L_HOVER = "#ECEFF6"
L_PRESSED = "#E0E5EF"
L_DISABLED_BG = "#ECEFF4"
L_DISABLED_TEXT = "#98A0B2"
L_ACCENT_TINT = "#FDECEF"
L_HEADER_BG = "#EEF1F7"
L_SCROLL = "#C2C9D6"
L_SCROLL_HOVER = "#9FA8BA"

class MaterialStyle(QProxyStyle):
    """绘制 Material 选择控件与折线箭头，不依赖外部图片资源。"""

    _ARROWS = {
        QStyle.PE_IndicatorArrowUp: "up",
        QStyle.PE_IndicatorArrowDown: "down",
        QStyle.PE_IndicatorArrowLeft: "left",
        QStyle.PE_IndicatorArrowRight: "right",
        QStyle.PE_IndicatorSpinUp: "up",
        QStyle.PE_IndicatorSpinDown: "down",
    }

    def drawPrimitive(self, element, option, painter, widget=None):  # noqa: N802
        if element in (QStyle.PE_IndicatorCheckBox, QStyle.PE_IndicatorRadioButton):
            self._draw_selection_control(element, option, painter)
            return
        direction = self._ARROWS.get(element)
        if direction is None:
            super().drawPrimitive(element, option, painter, widget)
            return
        if painter is None or option is None:
            return
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing, True)
        group = QPalette.Active if option.state & QStyle.State_Enabled else QPalette.Disabled
        color = option.palette.color(group, QPalette.ButtonText)
        painter.setPen(QPen(color, 1.8, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
        painter.setBrush(Qt.NoBrush)

        rect = option.rect
        cx, cy = rect.center().x(), rect.center().y()
        width = max(6.0, min(10.0, rect.width() * 0.55, rect.height() * 1.2))
        half_w, half_h = width / 2, width / 4
        path = QPainterPath()
        if direction == "up":
            path.moveTo(cx - half_w, cy + half_h)
            path.lineTo(cx, cy - half_h)
            path.lineTo(cx + half_w, cy + half_h)
        elif direction == "down":
            path.moveTo(cx - half_w, cy - half_h)
            path.lineTo(cx, cy + half_h)
            path.lineTo(cx + half_w, cy - half_h)
        elif direction == "left":
            path.moveTo(cx + half_h, cy - half_w)
            path.lineTo(cx - half_h, cy)
            path.lineTo(cx + half_h, cy + half_w)
        else:
            path.moveTo(cx - half_h, cy - half_w)
            path.lineTo(cx + half_h, cy)
            path.lineTo(cx - half_h, cy + half_w)
        painter.drawPath(path)
        painter.restore()

    @staticmethod
    def _draw_selection_control(element, option, painter) -> None:
        if painter is None or option is None:
            return
        state = option.state
        enabled = bool(state & QStyle.State_Enabled)
        checked = bool(state & (QStyle.State_On | QStyle.State_NoChange))
        group = QPalette.Active if enabled else QPalette.Disabled
        accent = QColor(option.palette.color(group, QPalette.Highlight))
        border = QColor(option.palette.color(group, QPalette.ButtonText))
        surface = QColor(option.palette.color(group, QPalette.Base))
        on_accent = QColor(option.palette.color(group, QPalette.HighlightedText))
        if not enabled:
            accent = QColor(border)
            on_accent = QColor(surface)
        elif state & (QStyle.State_MouseOver | QStyle.State_HasFocus):
            border = QColor(accent)

        painter.save()
        painter.setRenderHint(QPainter.Antialiasing, True)
        bounds = QRectF(option.rect)
        side = max(12.0, min(18.0, bounds.width() - 2, bounds.height() - 2))
        rect = QRectF(0, 0, side, side)
        rect.moveCenter(bounds.center())
        is_radio = element == QStyle.PE_IndicatorRadioButton

        if enabled and state & (QStyle.State_MouseOver | QStyle.State_HasFocus):
            halo = QColor(accent)
            halo.setAlpha(24)
            painter.setPen(Qt.NoPen)
            painter.setBrush(halo)
            halo_rect = bounds.adjusted(1, 1, -1, -1)
            if is_radio:
                painter.drawEllipse(halo_rect)
            else:
                painter.drawRoundedRect(halo_rect, 6, 6)

        painter.setPen(QPen(accent if checked else border, 1.8))
        painter.setBrush(surface)
        if is_radio:
            painter.drawEllipse(rect)
            if checked:
                painter.setPen(Qt.NoPen)
                painter.setBrush(accent)
                dot = QRectF(0, 0, side * 0.46, side * 0.46)
                dot.moveCenter(rect.center())
                painter.drawEllipse(dot)
            painter.restore()
            return

        if checked:
            painter.setBrush(accent)
        painter.drawRoundedRect(rect, 4, 4)
        if checked:
            painter.setPen(QPen(on_accent, 2, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
            painter.setBrush(Qt.NoBrush)
            path = QPainterPath()
            if state & QStyle.State_NoChange:
                path.moveTo(rect.left() + side * 0.25, rect.center().y())
                path.lineTo(rect.right() - side * 0.25, rect.center().y())
            else:
                path.moveTo(rect.left() + side * 0.23, rect.top() + side * 0.52)
                path.lineTo(rect.left() + side * 0.43, rect.top() + side * 0.70)
                path.lineTo(rect.left() + side * 0.78, rect.top() + side * 0.29)
            painter.drawPath(path)
        painter.restore()


LIGHT_TOKENS = {
    "window": L_BG,
    "surface": L_SURFACE,
    "surface_variant": "#F5F7FB",
    "text": L_TEXT,
    "muted": L_TEXT_MUTED,
    "line": L_LINE,
    "line_strong": L_LINE_STRONG,
    "card_hover_border": "#BFC9DE",
    "hover": L_HOVER,
    "pressed": L_PRESSED,
    "disabled_bg": L_DISABLED_BG,
    "disabled_text": L_DISABLED_TEXT,
    "accent": RED,
    "accent_hover": ACCENT_DARK,
    "accent_pressed": "#870A20",
    "accent_tint": L_ACCENT_TINT,
    "on_accent": WHITE,
    "secondary": "#2B5496",
    "secondary_tint": "#EAF0FB",
    "success": "#147D45",
    "success_tint": "#E6F5EC",
    "warn": "#9A5B00",
    "warn_tint": "#FFF3DC",
    "header": L_HEADER_BG,
    "scroll": L_SCROLL,
    "scroll_hover": L_SCROLL_HOVER,
    "tooltip": "#232734",
    "radius_card": "20px",
    "radius_control": "10px",
    "radius_small": "8px",
    "radius_chip": "14px",
    "border": "1px",
    "button_weight": "600",
}

CONSTRUCTIVIST_TOKENS = {
    "window": "#101218",
    "surface": "#191D26",
    "surface_variant": "#222734",
    "text": "#F4F6FA",
    "muted": "#AEB6C8",
    "line": "#2E3546",
    "line_strong": "#424B62",
    "card_hover_border": "#4D5875",
    "hover": "#2A3142",
    "pressed": "#353E54",
    "disabled_bg": "#1D212C",
    "disabled_text": "#6F788D",
    "accent": "#FF5C77",
    "accent_hover": "#FF758C",
    "accent_pressed": "#DF445E",
    "accent_tint": "#451C27",
    "on_accent": WHITE,
    "secondary": "#8AB4F8",
    "secondary_tint": "#1D2C47",
    "success": "#75D99B",
    "success_tint": "#173828",
    "warn": "#FFC174",
    "warn_tint": "#3B2B14",
    "header": "#1F2430",
    "scroll": "#475066",
    "scroll_hover": "#65718E",
    "tooltip": "#F4F6FA",
    "radius_card": "20px",
    "radius_control": "10px",
    "radius_small": "8px",
    "radius_chip": "14px",
    "border": "1px",
    "button_weight": "600",
}


def _build_stylesheet(t: Dict[str, str]) -> str:
    """用语义令牌生成组件 QSS；布局尺寸在 Python 组件中统一维护。"""
    return f"""
QWidget {{
    font-family: {UI_FONT};
    font-size: 13px;
    color: {t['text']};
}}
QMainWindow, QDialog, QMessageBox {{ background: {t['window']}; }}
QWidget#WorkspacePage, QWidget#PageContent, QWidget#WorkspaceStack, QScrollArea {{ background: transparent; }}
QLabel {{ background: transparent; }}

/* 应用栏与文字层级 */
QFrame#AppHeader {{ background: transparent; border: none; }}
QLabel#AppTitle {{ font-size: 22px; font-weight: 700; color: {t['text']}; }}
QLabel#AppSubtitle {{ font-size: 12px; color: {t['muted']}; }}
QLabel#CardTitle {{ font-size: 15px; font-weight: 650; color: {t['text']}; }}
QLabel#CardSubtitle {{ font-size: 12px; color: {t['muted']}; }}
QLabel#CardStep {{
    background: {t['accent_tint']};
    color: {t['accent']};
    border-radius: {t['radius_small']};
    padding: 2px 7px;
    font-size: 11px;
    font-weight: 700;
    min-height: 18px;
}}
QLabel#HintLabel {{ color: {t['muted']}; font-size: 12px; }}
QLabel#SectionLabel {{ font-weight: 600; }}
QLabel#Banner, QLabel#MetaBadge, QLabel#EngineBadge, QLabel#InfoBadge {{
    background: {t['surface']};
    color: {t['muted']};
    border: {t['border']} solid {t['line']};
    border-radius: 14px;
    padding: 4px 11px;
    font-size: 12px;
}}
QLabel#MetaBadge, QLabel#EngineBadge {{
    background: {t['accent_tint']};
    color: {t['accent']};
    border-color: transparent;
    font-weight: 600;
}}
QLabel#InfoBadge {{
    background: {t['secondary_tint']};
    color: {t['secondary']};
    border-color: transparent;
    font-weight: 600;
}}
QLabel#VersionBadge {{
    color: {t['secondary']};
    background: {t['secondary_tint']};
    border-radius: 10px;
    padding: 2px 8px;
    font-size: 11px;
    font-weight: 600;
}}
QLabel#LogState {{ color: {t['muted']}; font-size: 12px; font-weight: 600; }}
QLabel#PreviewSummary, QLabel#SplitPreviewPill {{
    background: {t['surface_variant']};
    color: {t['muted']};
    border: 1px solid {t['line']};
    border-radius: {t['radius_small']};
    padding: 6px 10px;
    font-size: 12px;
}}
QLabel#PreviewSummary[state="danger"], QLabel#SplitPreviewPill[state="danger"] {{
    background: {t['accent_tint']};
    color: {t['accent']};
    border-color: transparent;
}}
QLabel#PreviewSummary[state="success"], QLabel#SplitPreviewPill[state="success"] {{
    background: {t['success_tint']};
    color: {t['success']};
    border-color: transparent;
}}
QLabel#SplitPreviewPill[state="warn"] {{
    background: {t['warn_tint']};
    color: {t['warn']};
    border-color: transparent;
}}

/* Bento 卡片：实际投影由 CardElevationAnimator 按当前主题平滑过渡 */
QFrame#BentoCard {{
    background: {t['surface']};
    border: {t['border']} solid {t['line']};
    border-radius: {t['radius_card']};
}}
QFrame#BentoCard[hovered="true"] {{
    border-color: {t['card_hover_border']};
}}
QFrame#Divider {{ background: {t['line']}; max-height: 1px; border: none; }}

/* 按钮：Filled / Tonal / Quiet / Chip 四种层级 */
QPushButton {{
    background: {t['surface']};
    color: {t['text']};
    border: {t['border']} solid {t['line_strong']};
    border-radius: {t['radius_control']};
    padding: 0 14px;
    min-height: 32px;
    font-weight: {t['button_weight']};
}}
QPushButton:hover {{ background: {t['hover']}; border-color: {t['muted']}; }}
QPushButton:pressed {{ background: {t['pressed']}; }}
QPushButton:focus {{ border-color: {t['accent']}; }}
QPushButton:disabled {{
    background: {t['disabled_bg']};
    border-color: {t['line']};
    color: {t['disabled_text']};
}}
QPushButton#PrimaryButton {{
    background: {t['accent']};
    border-color: {t['accent']};
    color: {t['on_accent']};
    padding: 0 18px;
    min-height: 36px;
}}
QPushButton#PrimaryButton:hover {{ background: {t['accent_hover']}; border-color: {t['accent_hover']}; }}
QPushButton#PrimaryButton:pressed {{ background: {t['accent_pressed']}; border-color: {t['accent_pressed']}; }}
QPushButton#PrimaryButton:disabled {{
    background: {t['disabled_bg']};
    border-color: {t['disabled_bg']};
    color: {t['disabled_text']};
}}
QPushButton#TonalButton {{
    background: {t['surface_variant']};
    border-color: {t['line']};
    color: {t['text']};
}}
QPushButton#TonalButton:hover {{ background: {t['accent_tint']}; color: {t['accent']}; border-color: {t['accent']}; }}
QPushButton#QuietButton {{ background: transparent; border-color: transparent; color: {t['muted']}; padding: 0 10px; }}
QPushButton#QuietButton:hover {{ background: {t['hover']}; color: {t['text']}; border-color: transparent; }}
QPushButton#ChipButton {{
    background: {t['secondary_tint']};
    color: {t['secondary']};
    border: 1px solid transparent;
    border-radius: {t['radius_chip']};
    padding: 2px 10px;
    min-height: 24px;
    font-size: 11px;
    font-weight: 600;
}}
QPushButton#ChipButton:hover {{ border-color: {t['secondary']}; background: {t['surface_variant']}; }}
QPushButton#ChipButton:disabled {{ background: {t['disabled_bg']}; color: {t['disabled_text']}; border-color: transparent; }}

/* 输入与选择控件 */
QLineEdit, QComboBox, QSpinBox {{
    background: {t['surface_variant']};
    color: {t['text']};
    border: 1px solid {t['line_strong']};
    border-radius: {t['radius_control']};
    padding: 4px 9px;
    min-height: 22px;
    selection-background-color: {t['accent']};
    selection-color: {t['on_accent']};
}}
QPlainTextEdit, QListWidget, QTableWidget {{
    background: {t['surface_variant']};
    color: {t['text']};
    border: 1px solid {t['line']};
    border-radius: 12px;
    padding: 5px;
    selection-background-color: {t['accent_tint']};
    selection-color: {t['text']};
}}
QLineEdit:focus, QComboBox:focus, QSpinBox:focus, QPlainTextEdit:focus,
QListWidget:focus, QTableWidget:focus {{ border: 1px solid {t['accent']}; }}
QLineEdit:disabled, QComboBox:disabled, QSpinBox:disabled, QPlainTextEdit:disabled,
QListWidget:disabled, QTableWidget:disabled {{
    background: {t['disabled_bg']};
    color: {t['disabled_text']};
    border-color: {t['line']};
}}
QLineEdit {{ placeholder-text-color: {t['disabled_text']}; }}
QLineEdit[dragActive="true"] {{ background: {t['accent_tint']}; border: 2px solid {t['accent']}; }}
QCheckBox, QRadioButton {{ spacing: 8px; min-height: 24px; background: transparent; }}
QCheckBox::indicator, QRadioButton::indicator {{ width: 20px; height: 20px; }}
QCheckBox:disabled, QRadioButton:disabled {{ color: {t['disabled_text']}; }}
/* 保持原生下拉/微调箭头，避免 Fusion 在 QSS 子控件下停止绘制。 */
QComboBox QAbstractItemView {{
    background: {t['surface']};
    color: {t['text']};
    border: 1px solid {t['line_strong']};
    border-radius: 8px;
    padding: 4px;
    selection-background-color: {t['accent_tint']};
    selection-color: {t['text']};
    outline: 0;
}}

/* 拖放区、列表与安全预览 */
QListWidget#DropList {{
    background: {t['surface_variant']};
    border: 1px dashed {t['line_strong']};
    border-radius: 12px;
    padding: 6px;
}}
QListWidget#DropList[dragActive="true"] {{
    background: {t['accent_tint']};
    border: 2px solid {t['accent']};
}}
QListWidget::item {{ padding: 6px 8px; border-radius: {t['radius_small']}; }}
QListWidget::item:hover {{ background: {t['hover']}; }}
QListWidget::item:selected {{ background: {t['accent_tint']}; color: {t['text']}; }}
QTableWidget {{ gridline-color: {t['line']}; alternate-background-color: {t['surface_variant']}; }}
QTableWidget::item {{ padding: 5px 8px; border-bottom: 1px solid {t['line']}; }}
QTableWidget::item:selected {{ background: {t['accent_tint']}; color: {t['text']}; }}
QHeaderView::section {{
    background: {t['header']};
    color: {t['muted']};
    border: none;
    border-bottom: 1px solid {t['line_strong']};
    border-right: 1px solid {t['line']};
    padding: 7px 8px;
    font-weight: 600;
}}
QTableCornerButton::section {{ background: {t['header']}; border: none; }}

/* 进度、滚动与系统区域 */
QProgressBar {{
    border: none;
    border-radius: 7px;
    background: {t['surface_variant']};
    min-height: 22px;
    max-height: 22px;
    text-align: center;
    color: {t['muted']};
    font-size: 11px;
}}
QProgressBar::chunk {{ background: {t['accent']}; border-radius: 7px; }}
QScrollBar:vertical {{ background: transparent; width: 10px; margin: 0; }}
QScrollBar::handle:vertical {{ background: {t['scroll']}; border-radius: 5px; min-height: 28px; }}
QScrollBar::handle:vertical:hover {{ background: {t['scroll_hover']}; }}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0; }}
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {{ background: transparent; }}
QScrollBar:horizontal {{ background: transparent; height: 10px; margin: 0; }}
QScrollBar::handle:horizontal {{ background: {t['scroll']}; border-radius: 5px; min-width: 28px; }}
QScrollBar::handle:horizontal:hover {{ background: {t['scroll_hover']}; }}
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{ width: 0; }}
QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal {{ background: transparent; }}
QMenuBar {{ background: {t['window']}; border: none; }}
QMenuBar::item {{ padding: 5px 10px; background: transparent; }}
QMenuBar::item:selected {{ background: {t['hover']}; border-radius: {t['radius_small']}; }}
QMenu {{ background: {t['surface']}; border: 1px solid {t['line']}; border-radius: 10px; padding: 5px; }}
QMenu::item {{ padding: 7px 26px; border-radius: {t['radius_small']}; }}
QMenu::item:selected {{ background: {t['accent_tint']}; color: {t['text']}; }}
QStatusBar {{ background: {t['window']}; color: {t['muted']}; border-top: 1px solid {t['line']}; }}
QStatusBar::item {{ border: none; }}
QToolTip {{
    background: {t['tooltip']};
    color: {t['surface']};
    border: 1px solid {t['tooltip']};
    border-radius: {t['radius_small']};
    padding: 6px 9px;
}}
QPlainTextEdit#LogView {{
    font-family: {MONO_FONT};
    font-size: 12px;
    background: {t['surface_variant']};
}}
"""

LIGHT_STYLESHEET = _build_stylesheet(LIGHT_TOKENS)
APP_STYLESHEET = _build_stylesheet(CONSTRUCTIVIST_TOKENS)
THEMES: Dict[str, str] = {
    "light": LIGHT_STYLESHEET,
    "constructivist": APP_STYLESHEET,
}
DEFAULT_THEME = "light"


def _palette(tokens: Dict[str, str]) -> QPalette:
    palette = QPalette()
    palette.setColor(QPalette.Window, QColor(tokens["window"]))
    palette.setColor(QPalette.WindowText, QColor(tokens["text"]))
    palette.setColor(QPalette.Base, QColor(tokens["surface_variant"]))
    palette.setColor(QPalette.AlternateBase, QColor(tokens["surface_variant"]))
    palette.setColor(QPalette.Text, QColor(tokens["text"]))
    palette.setColor(QPalette.Button, QColor(tokens["surface"]))
    palette.setColor(QPalette.ButtonText, QColor(tokens["text"]))
    palette.setColor(QPalette.Highlight, QColor(tokens["accent"]))
    palette.setColor(QPalette.HighlightedText, QColor(tokens["on_accent"]))
    palette.setColor(QPalette.ToolTipBase, QColor(tokens["tooltip"]))
    palette.setColor(QPalette.ToolTipText, QColor(tokens["surface"]))
    palette.setColor(QPalette.PlaceholderText, QColor(tokens["disabled_text"]))
    palette.setColor(QPalette.Disabled, QPalette.Text, QColor(tokens["disabled_text"]))
    palette.setColor(QPalette.Disabled, QPalette.ButtonText, QColor(tokens["disabled_text"]))
    palette.setColor(QPalette.Disabled, QPalette.Base, QColor(tokens["disabled_bg"]))
    palette.setColor(QPalette.Disabled, QPalette.Button, QColor(tokens["disabled_bg"]))
    return palette


def resolve_theme_name(name: Optional[str] = None) -> str:
    """显式参数 > 环境变量 > 默认值；``dark`` 别名映射为深色主题，非法值回退浅色。"""
    candidate = (name or os.environ.get("PRISMSHEET_THEME") or DEFAULT_THEME).strip().lower()
    if candidate == "dark":
        return "constructivist"
    return candidate if candidate in THEMES else DEFAULT_THEME


def apply_theme(app: QApplication, name: Optional[str] = None) -> str:
    """应用主题，并同步已创建卡片的主题感知阴影。"""
    theme = resolve_theme_name(name)
    base_style = QStyleFactory.create("Fusion")
    app.setStyle(MaterialStyle(base_style))
    app.setFont(QFont("Microsoft YaHei UI", 10))
    app.setPalette(_palette(LIGHT_TOKENS if theme == "light" else CONSTRUCTIVIST_TOKENS))
    app.setProperty("prismTheme", theme)
    app.setStyleSheet(THEMES[theme])
    for widget in app.allWidgets():
        update_elevation = getattr(widget, "update_elevation", None)
        if callable(update_elevation):
            update_elevation(theme)
    for widget in app.allWidgets():
        if widget.objectName() == "BentoGrid":
            refresh = getattr(widget, "refresh", None)
            if callable(refresh):
                refresh()
    return theme


ICON_SIZES = (16, 24, 32, 48, 64, 128, 256)


def render_icon_image(size: int) -> QImage:
    """绘制单尺寸应用图标：品牌红圆角方块 + 白色 3×3 表格网格。"""
    image = QImage(size, size, QImage.Format_ARGB32)
    image.fill(Qt.transparent)
    painter = QPainter(image)
    painter.setRenderHint(QPainter.Antialiasing, True)
    s = float(size)
    painter.setPen(Qt.NoPen)
    painter.setBrush(QColor(RED))
    painter.drawRoundedRect(QRectF(0, 0, s, s), s * 0.22, s * 0.22)
    painter.setBrush(QColor(WHITE))
    left, top, cell = s * 0.22, s * 0.22, s * 0.20
    for row in range(3):
        for col in range(3):
            painter.drawRect(QRectF(left + col * cell, top + row * cell, cell * 0.86, cell * 0.86))
    painter.end()
    return image


def resource_path(relative: str) -> Path:
    """定位源码运行或 PyInstaller 冻结后随程序发布的资源文件。"""
    if getattr(sys, "frozen", False):
        base = Path(getattr(sys, "_MEIPASS", Path(sys.executable).resolve().parent))
    else:
        base = Path(__file__).resolve().parent.parent
    return base / relative


def make_app_icon() -> QIcon:
    """优先加载发布图标；资源缺失时回退到内置绘制，避免启动失败。"""
    icon_path = resource_path("assets/icon.ico")
    if icon_path.is_file():
        icon = QIcon(str(icon_path))
        if not icon.isNull():
            return icon
    icon = QIcon()
    for px in ICON_SIZES:
        icon.addPixmap(QPixmap.fromImage(render_icon_image(px)))
    return icon

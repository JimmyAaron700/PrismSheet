# -*- coding: utf-8 -*-
"""ui.motion —— Material Design 3 动效与交互组件。

包含：
* ``MaterialButton``：按下扩散涟漪（Ink Ripple），兼容全部 QSS 按钮层级；
* ``MaterialSegmentedBar`` & ``WorkspaceTabs``：M3 胶囊轨道滑动切换 + 无阴影裁切的页面过渡遮罩；
* ``CardElevationAnimator``：Bento 卡片悬停时平滑抬升投影与边框高亮；
* ``AnimatedProgressBar``：平滑进度插值与流光高光条；
* ``StatusPulseDot``：运行状态呼吸指示点。

设置环境变量 ``PRISMSHEET_REDUCE_MOTION=1`` 可随时降级为即时过渡。
"""

from __future__ import annotations

import math
import os
from typing import List, Optional

from PySide6.QtCore import (
    Property,
    QAbstractAnimation,
    QEasingCurve,
    QEvent,
    QObject,
    QPointF,
    QPropertyAnimation,
    QRectF,
    Qt,
    QVariantAnimation,
    Signal,
)
from PySide6.QtGui import QColor, QFont, QLinearGradient, QPainter, QPainterPath, QPen
from PySide6.QtWidgets import (
    QApplication,
    QGraphicsDropShadowEffect,
    QFrame,
    QScrollArea,
    QProgressBar,
    QPushButton,
    QSizePolicy,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)


def motion_enabled() -> bool:
    """是否启用动态过渡（设置 ``PRISMSHEET_REDUCE_MOTION=1`` 时关闭）。"""
    return os.environ.get("PRISMSHEET_REDUCE_MOTION", "").strip() != "1"


def _is_dark() -> bool:
    app = QApplication.instance()
    return bool(app and app.property("prismTheme") == "constructivist")


def _accent_color() -> QColor:
    return QColor("#FF5C77" if _is_dark() else "#C8102E")


def _window_bg_color() -> QColor:
    return QColor("#101218" if _is_dark() else "#F2F4F8")


# --------------------------------------------------------------------------
# Material 3 涟漪按钮
# --------------------------------------------------------------------------
class MaterialButton(QPushButton):
    """带 Material Design 3 按下涟漪的按钮（保留全部 QSS 样式与原生点击区域）。"""

    def __init__(self, text: str = "", parent: Optional[QWidget] = None) -> None:
        super().__init__(text, parent)
        self._ripple_pos = QPointF(0, 0)
        self._ripple_radius = 0.0
        self._ripple_max = 0.0
        self._ripple_alpha = 0.0
        self.setCursor(Qt.PointingHandCursor)

        self._radius_anim = QVariantAnimation(self)
        self._radius_anim.setDuration(260)
        self._radius_anim.setEasingCurve(QEasingCurve.OutCubic)
        self._radius_anim.valueChanged.connect(self._on_radius_step)

        self._fade_anim = QVariantAnimation(self)
        self._fade_anim.setDuration(200)
        self._fade_anim.setEasingCurve(QEasingCurve.OutCubic)
        self._fade_anim.valueChanged.connect(self._on_alpha_step)

    def _on_radius_step(self, value) -> None:
        self._ripple_radius = float(value)
        self.update()

    def _on_alpha_step(self, value) -> None:
        self._ripple_alpha = float(value)
        self.update()

    def mousePressEvent(self, event) -> None:  # noqa: N802
        if motion_enabled() and event.button() == Qt.LeftButton and self.isEnabled():
            pos = event.position()
            self._ripple_pos = pos
            w, h = float(self.width()), float(self.height())
            self._ripple_max = max(
                math.hypot(pos.x(), pos.y()),
                math.hypot(w - pos.x(), pos.y()),
                math.hypot(pos.x(), h - pos.y()),
                math.hypot(w - pos.x(), h - pos.y()),
            )
            self._fade_anim.stop()
            self._ripple_alpha = 0.22
            self._radius_anim.stop()
            self._radius_anim.setStartValue(4.0)
            self._radius_anim.setEndValue(max(12.0, self._ripple_max))
            self._radius_anim.start()
        super().mousePressEvent(event)

    def mouseReleaseEvent(self, event) -> None:  # noqa: N802
        if motion_enabled() and self._ripple_alpha > 0.0:
            self._fade_anim.stop()
            self._fade_anim.setStartValue(self._ripple_alpha)
            self._fade_anim.setEndValue(0.0)
            self._fade_anim.start()
        super().mouseReleaseEvent(event)

    def hideEvent(self, event) -> None:  # noqa: N802
        self._radius_anim.stop()
        self._fade_anim.stop()
        self._ripple_alpha = 0.0
        super().hideEvent(event)

    def paintEvent(self, event) -> None:  # noqa: N802
        super().paintEvent(event)
        if self._ripple_alpha <= 0.004 or self._ripple_radius <= 0.0:
            return
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing, True)
        radius = 14.0 if self.objectName() == "ChipButton" else 10.0
        clip = QPainterPath()
        clip.addRoundedRect(QRectF(self.rect()), radius, radius)
        painter.setClipPath(clip)

        color = QColor("#FFFFFF") if self.objectName() == "PrimaryButton" else _accent_color()
        color.setAlphaF(max(0.0, min(1.0, self._ripple_alpha)))
        painter.setPen(Qt.NoPen)
        painter.setBrush(color)
        painter.drawEllipse(self._ripple_pos, self._ripple_radius, self._ripple_radius)
        painter.end()


# --------------------------------------------------------------------------
# M3 分段胶囊导航 + 无裁切页面过渡
# --------------------------------------------------------------------------
class MaterialSegmentedBar(QWidget):
    """Material 3 胶囊导航条：选中指示胶囊带弹性滑入动画。"""

    currentChanged = Signal(int)
    labelsChanged = Signal()

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setObjectName("SegmentedBar")
        self._labels: List[str] = []
        self._current = 0
        self._hovered = -1
        self._ind_x = 4.0
        self._ind_w = 100.0
        self.setMouseTracking(True)
        self.setCursor(Qt.PointingHandCursor)
        self.setFixedHeight(42)
        self.setSizePolicy(QSizePolicy.Maximum, QSizePolicy.Fixed)

        self._anim_x = QPropertyAnimation(self, b"indicatorX", self)
        self._anim_x.setDuration(220)
        self._anim_x.setEasingCurve(QEasingCurve.OutCubic)

        self._anim_w = QPropertyAnimation(self, b"indicatorW", self)
        self._anim_w.setDuration(220)
        self._anim_w.setEasingCurve(QEasingCurve.OutCubic)

    def _get_ind_x(self) -> float:
        return self._ind_x

    def _set_ind_x(self, val: float) -> None:
        self._ind_x = float(val)
        self.update()

    indicatorX = Property(float, _get_ind_x, _set_ind_x)

    def _get_ind_w(self) -> float:
        return self._ind_w

    def _set_ind_w(self, val: float) -> None:
        self._ind_w = float(val)
        self.update()

    indicatorW = Property(float, _get_ind_w, _set_ind_w)

    def add_tab(self, text: str) -> int:
        self._labels.append(text)
        self.labelsChanged.emit()
        idx = len(self._labels) - 1
        self.updateGeometry()
        self._sync_indicator(animate=False)
        self.update()
        return idx

    def count(self) -> int:
        return len(self._labels)

    def currentIndex(self) -> int:  # noqa: N802
        return self._current

    def tabText(self, index: int) -> str:  # noqa: N802
        return self._labels[index] if 0 <= index < len(self._labels) else ""

    def setTabText(self, index: int, text: str) -> None:  # noqa: N802
        if 0 <= index < len(self._labels):
            self._labels[index] = text
            self.labelsChanged.emit()
            self.updateGeometry()
            self._sync_indicator(animate=False)
            self.update()

    def setCurrentIndex(self, index: int) -> None:  # noqa: N802
        if not 0 <= index < len(self._labels) or index == self._current:
            return
        self._current = index
        self._sync_indicator(animate=motion_enabled() and self.isVisible())
        self.currentChanged.emit(index)

    def _segment_rects(self) -> List[QRectF]:
        if not self._labels:
            return []
        pad = 4.0
        gap = 4.0
        inner_h = max(24.0, self.height() - pad * 2)
        fm = self.fontMetrics()
        widths = [max(98.0, fm.horizontalAdvance(t) + 34.0) for t in self._labels]
        rects: List[QRectF] = []
        x = pad
        for w in widths:
            rects.append(QRectF(x, pad, w, inner_h))
            x += w + gap
        return rects

    def sizeHint(self):  # noqa: N802
        rects = self._segment_rects()
        total_w = int(rects[-1].right() + 4) if rects else 120
        return super().sizeHint().expandedTo(QRectF(0, 0, total_w, 42).toRect().size())

    def minimumSizeHint(self):  # noqa: N802
        return self.sizeHint()

    def _sync_indicator(self, animate: bool) -> None:
        rects = self._segment_rects()
        if not 0 <= self._current < len(rects):
            return
        target = rects[self._current]
        if not animate:
            self._anim_x.stop()
            self._anim_w.stop()
            self._ind_x = target.x()
            self._ind_w = target.width()
            self.update()
            return
        self._anim_x.stop()
        self._anim_x.setStartValue(self._ind_x)
        self._anim_x.setEndValue(target.x())
        self._anim_x.start()

        self._anim_w.stop()
        self._anim_w.setStartValue(self._ind_w)
        self._anim_w.setEndValue(target.width())
        self._anim_w.start()

    def resizeEvent(self, event) -> None:  # noqa: N802
        super().resizeEvent(event)
        self._sync_indicator(animate=False)

    def mouseMoveEvent(self, event) -> None:  # noqa: N802
        pos = event.position()
        hit = -1
        for idx, r in enumerate(self._segment_rects()):
            if r.contains(pos):
                hit = idx
                break
        if hit != self._hovered:
            self._hovered = hit
            self.update()

    def leaveEvent(self, event) -> None:  # noqa: N802
        self._hovered = -1
        self.update()
        super().leaveEvent(event)

    def mousePressEvent(self, event) -> None:  # noqa: N802
        if event.button() == Qt.LeftButton:
            pos = event.position()
            for idx, r in enumerate(self._segment_rects()):
                if r.contains(pos):
                    self.setCurrentIndex(idx)
                    break
        super().mousePressEvent(event)

    def paintEvent(self, event) -> None:  # noqa: N802
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing, True)
        dark = _is_dark()

        track_bg = QColor("#1C202B" if dark else "#E6EAF2")
        track_border = QColor("#2D3446" if dark else "#D6DCE8")
        pill_bg = QColor("#2A3142" if dark else "#FFFFFF")
        pill_border = QColor("#FF5C77" if dark else "#C8102E")
        hover_bg = QColor(255, 255, 255, 18) if dark else QColor(255, 255, 255, 130)
        text_active = QColor("#FF7A90" if dark else "#C8102E")
        text_muted = QColor("#AEB6C8" if dark else "#586074")

        full = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
        painter.setPen(QPen(track_border, 1.0))
        painter.setBrush(track_bg)
        painter.drawRoundedRect(full, 15, 15)

        rects = self._segment_rects()
        if 0 <= self._hovered < len(rects) and self._hovered != self._current:
            painter.setPen(Qt.NoPen)
            painter.setBrush(hover_bg)
            painter.drawRoundedRect(rects[self._hovered], 11, 11)

        if rects:
            ind_rect = QRectF(self._ind_x, 4.0, self._ind_w, max(24.0, self.height() - 8.0))
            painter.setPen(QPen(pill_border, 1.4))
            painter.setBrush(pill_bg)
            painter.drawRoundedRect(ind_rect, 11, 11)

        font = QFont(self.font())
        for idx, rect in enumerate(rects):
            is_active = idx == self._current
            font.setWeight(QFont.DemiBold if is_active else QFont.Medium)
            painter.setFont(font)
            painter.setPen(text_active if is_active else text_muted)
            painter.drawText(rect, Qt.AlignCenter, self._labels[idx])
        painter.end()


class _PageFadeOverlay(QWidget):
    """切换页签时的轻柔顶层遮罩渐隐（不使用 QGraphicsOpacityEffect，绝不破坏子卡片阴影）。"""

    def __init__(self, parent: QWidget) -> None:
        super().__init__(parent)
        self._alpha = 0
        self.setAttribute(Qt.WA_TransparentForMouseEvents, True)
        self.setAttribute(Qt.WA_NoSystemBackground, True)
        self.hide()

        self._anim = QVariantAnimation(self)
        self._anim.setDuration(140)
        self._anim.setEasingCurve(QEasingCurve.OutCubic)
        self._anim.valueChanged.connect(self._on_step)
        self._anim.finished.connect(self.hide)

    def _on_step(self, value) -> None:
        self._alpha = int(value)
        self.update()

    def trigger(self) -> None:
        if not motion_enabled() or not self.isVisibleTo(self.parentWidget()):
            return
        self.setGeometry(self.parentWidget().rect())
        self.raise_()
        self._alpha = 85
        self.show()
        self._anim.stop()
        self._anim.setStartValue(85)
        self._anim.setEndValue(0)
        self._anim.start()

    def paintEvent(self, event) -> None:  # noqa: N802
        if self._alpha <= 0:
            return
        painter = QPainter(self)
        color = _window_bg_color()
        color.setAlpha(self._alpha)
        painter.fillRect(self.rect(), color)
        painter.end()


class _NavigationStrip(QScrollArea):
    """短导航保持胶囊原宽。标签超出可用宽度时仅导航行滚动。"""

    def __init__(self, bar: MaterialSegmentedBar, parent: QWidget) -> None:
        super().__init__(parent)
        self.bar = bar
        self.setFrameShape(QFrame.NoFrame)
        self.setFocusPolicy(Qt.NoFocus)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.setWidget(bar)
        self.viewport().setAutoFillBackground(False)
        self.horizontalScrollBar().rangeChanged.connect(self._sync_height)
        bar.currentChanged.connect(self.reveal_current)
        self.refresh()

    def _sync_height(self) -> None:
        scroll = self.horizontalScrollBar()
        extra = scroll.sizeHint().height() if scroll.maximum() > 0 else 0
        self.setFixedHeight(self.bar.height() + extra)

    def refresh(self) -> None:
        self.bar.resize(self.bar.sizeHint())
        self.bar._sync_indicator(animate=False)
        self._sync_height()
        self.reveal_current()

    def reveal_current(self) -> None:
        rects = self.bar._segment_rects()
        if rects:
            rect = rects[self.bar.currentIndex()]
            self.ensureVisible(round(rect.center().x()), 0, round(rect.width() / 2) + 4, 0)

    def resizeEvent(self, event) -> None:  # noqa: N802
        super().resizeEvent(event)
        self.reveal_current()


class WorkspaceTabs(QWidget):
    """Material 3 分段胶囊工作区切换器（API 兼容 QTabWidget）。"""

    currentChanged = Signal(int)

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setObjectName("WorkspaceTabs")
        self._bar = MaterialSegmentedBar(self)
        self._stack = QStackedWidget(self)
        self._stack.setObjectName("WorkspaceStack")
        self._overlay = _PageFadeOverlay(self._stack)

        self._navigation = _NavigationStrip(self._bar, self)
        self._bar.labelsChanged.connect(self._navigation.refresh)
        self._bar.installEventFilter(self)

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(8)
        root.addWidget(self._navigation)
        root.addWidget(self._stack, 1)

        self._bar.currentChanged.connect(self._on_bar_changed)
        self._stack.installEventFilter(self)

    def eventFilter(self, watched, event) -> bool:  # noqa: N802
        if watched is self._bar and event.type() in (QEvent.FontChange, QEvent.StyleChange):
            self._navigation.refresh()
        if watched is self._stack and event.type() == QEvent.Resize:
            self._overlay.setGeometry(self._stack.rect())
        return super().eventFilter(watched, event)

    def _on_bar_changed(self, index: int) -> None:
        self._stack.setCurrentIndex(index)
        if motion_enabled() and self.isVisible():
            self._overlay.setGeometry(self._stack.rect())
            self._overlay.raise_()
            self._overlay.show()
            self._overlay._alpha = 85
            self._overlay._anim.stop()
            self._overlay._anim.setStartValue(85)
            self._overlay._anim.setEndValue(0)
            self._overlay._anim.start()
        self.currentChanged.emit(index)

    def addTab(self, widget: QWidget, label: str) -> int:  # noqa: N802
        self._stack.addWidget(widget)
        return self._bar.add_tab(label)

    def count(self) -> int:
        return self._stack.count()

    def widget(self, index: int) -> Optional[QWidget]:
        return self._stack.widget(index)

    def currentIndex(self) -> int:  # noqa: N802
        return self._stack.currentIndex()

    def currentWidget(self) -> Optional[QWidget]:  # noqa: N802
        return self._stack.currentWidget()

    def setCurrentIndex(self, index: int) -> None:  # noqa: N802
        if not 0 <= index < self._stack.count():
            return
        if index == self._stack.currentIndex():
            return
        self._bar.setCurrentIndex(index)

    def setCurrentWidget(self, widget: QWidget) -> None:  # noqa: N802
        idx = self._stack.indexOf(widget)
        if idx >= 0:
            self.setCurrentIndex(idx)

    def tabBar(self) -> MaterialSegmentedBar:  # noqa: N802
        return self._bar

    def setDocumentMode(self, _enabled: bool) -> None:  # noqa: N802
        pass


# --------------------------------------------------------------------------
# Bento 卡片悬停海拔动效
# --------------------------------------------------------------------------
class CardElevationAnimator(QObject):
    """鼠标悬停 Bento 卡片时平滑抬升投影深度，不改变几何位置。"""

    def __init__(self, card: QWidget, shadow: QGraphicsDropShadowEffect) -> None:
        super().__init__(card)
        self._card = card
        self._shadow = shadow
        self._hovered = False

        self._blur_anim = QVariantAnimation(self)
        self._blur_anim.setDuration(170)
        self._blur_anim.setEasingCurve(QEasingCurve.OutCubic)
        self._blur_anim.valueChanged.connect(lambda v: self._shadow.setBlurRadius(float(v)))

        self._offset_anim = QVariantAnimation(self)
        self._offset_anim.setDuration(170)
        self._offset_anim.setEasingCurve(QEasingCurve.OutCubic)
        self._offset_anim.valueChanged.connect(lambda v: self._shadow.setOffset(0, float(v)))

        card.installEventFilter(self)

    def sync_theme(self, theme: str) -> None:
        dark = theme == "constructivist"
        base_blur = 20.0 if dark else 18.0
        hover_blur = 30.0 if dark else 28.0
        target_blur = hover_blur if self._hovered else base_blur
        target_offset = 6.0 if self._hovered else 3.0
        self._blur_anim.stop()
        self._offset_anim.stop()
        self._shadow.setBlurRadius(target_blur)
        self._shadow.setOffset(0, target_offset)
        alpha = 72 if dark else 26
        self._shadow.setColor(QColor(0, 0, 0, alpha) if dark else QColor(20, 30, 55, alpha))

    def eventFilter(self, watched, event) -> bool:  # noqa: N802
        if watched is self._card:
            etype = event.type()
            if etype == QEvent.Enter and not self._hovered:
                self._set_hovered(True)
            elif etype == QEvent.Leave and self._hovered:
                self._set_hovered(False)
        return super().eventFilter(watched, event)

    def _set_hovered(self, hovered: bool) -> None:
        self._hovered = hovered
        self._card.setProperty("hovered", hovered)
        self._card.style().unpolish(self._card)
        self._card.style().polish(self._card)

        dark = _is_dark()
        base_blur = 20.0 if dark else 18.0
        hover_blur = 30.0 if dark else 28.0
        end_blur = hover_blur if hovered else base_blur
        end_offset = 6.0 if hovered else 3.0

        if not motion_enabled() or not self._card.isVisible():
            self._shadow.setBlurRadius(end_blur)
            self._shadow.setOffset(0, end_offset)
            return

        self._blur_anim.stop()
        self._blur_anim.setStartValue(self._shadow.blurRadius())
        self._blur_anim.setEndValue(end_blur)
        self._blur_anim.start()

        self._offset_anim.stop()
        self._offset_anim.setStartValue(self._shadow.yOffset())
        self._offset_anim.setEndValue(end_offset)
        self._offset_anim.start()


# --------------------------------------------------------------------------
# 平滑进度条 + 流光指示器 & 状态呼吸灯
# --------------------------------------------------------------------------
class AnimatedProgressBar(QProgressBar):
    """平滑插值与柔和流光效果的 M3 进度条。"""

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self._display_value = 0.0
        self._shimmer_pos = -0.3

        self._val_anim = QVariantAnimation(self)
        self._val_anim.setDuration(160)
        self._val_anim.setEasingCurve(QEasingCurve.OutCubic)
        self._val_anim.valueChanged.connect(self._on_val_step)

        self._shimmer_anim = QVariantAnimation(self)
        self._shimmer_anim.setDuration(1300)
        self._shimmer_anim.setStartValue(-0.25)
        self._shimmer_anim.setEndValue(1.25)
        self._shimmer_anim.setLoopCount(-1)
        self._shimmer_anim.valueChanged.connect(self._on_shimmer_step)

    def _on_val_step(self, value) -> None:
        self._display_value = float(value)
        super().setValue(int(round(self._display_value)))

    def _on_shimmer_step(self, value) -> None:
        self._shimmer_pos = float(value)
        self.update()

    def setValue(self, value: int) -> None:  # noqa: N802
        clamped = max(self.minimum(), min(self.maximum(), int(value)))
        active = self.maximum() > self.minimum() and self.minimum() < clamped < self.maximum()
        if active and motion_enabled() and self.isVisible():
            if self._shimmer_anim.state() != QAbstractAnimation.Running:
                self._shimmer_anim.start()
        else:
            self._shimmer_anim.stop()

        if not motion_enabled() or not self.isVisible() or clamped <= self.minimum():
            self._val_anim.stop()
            self._display_value = float(clamped)
            super().setValue(clamped)
            return

        self._val_anim.stop()
        self._val_anim.setStartValue(float(self.value()))
        self._val_anim.setEndValue(float(clamped))
        self._val_anim.start()

    def hideEvent(self, event) -> None:  # noqa: N802
        self._val_anim.stop()
        self._shimmer_anim.stop()
        super().hideEvent(event)

    def paintEvent(self, event) -> None:  # noqa: N802
        super().paintEvent(event)
        span = self.maximum() - self.minimum()
        if span <= 0 or self.value() <= self.minimum() or self._shimmer_anim.state() != QAbstractAnimation.Running:
            return
        ratio = (self.value() - self.minimum()) / span
        fill_w = self.width() * ratio
        if fill_w < 16:
            return
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing, True)
        clip = QPainterPath()
        clip.addRoundedRect(QRectF(0, 0, fill_w, self.height()), 7, 7)
        painter.setClipPath(clip)

        cx = fill_w * self._shimmer_pos
        grad = QLinearGradient(cx - 40, 0, cx + 40, 0)
        grad.setColorAt(0.0, QColor(255, 255, 255, 0))
        grad.setColorAt(0.5, QColor(255, 255, 255, 65))
        grad.setColorAt(1.0, QColor(255, 255, 255, 0))
        painter.fillRect(QRectF(0, 0, fill_w, self.height()), grad)
        painter.end()


class StatusPulseDot(QWidget):
    """任务状态呼吸点：就绪为绿色静态圆点，运行中柔和脉冲。"""

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setFixedSize(14, 14)
        self._state = "idle"
        self._pulse = 0.0

        self._anim = QVariantAnimation(self)
        self._anim.setDuration(1200)
        self._anim.setStartValue(0.0)
        self._anim.setEndValue(1.0)
        self._anim.setLoopCount(-1)
        self._anim.setEasingCurve(QEasingCurve.InOutSine)
        self._anim.valueChanged.connect(self._on_pulse)

    def _on_pulse(self, value) -> None:
        self._pulse = float(value)
        self.update()

    def set_state(self, state: str) -> None:
        if state == self._state:
            return
        self._state = state
        if state in ("running", "cancelling") and motion_enabled() and self.isVisible():
            if self._anim.state() != QAbstractAnimation.Running:
                self._anim.start()
        else:
            self._anim.stop()
            self._pulse = 0.0
        self.update()

    def hideEvent(self, event) -> None:  # noqa: N802
        self._anim.stop()
        super().hideEvent(event)

    def paintEvent(self, event) -> None:  # noqa: N802
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing, True)
        dark = _is_dark()
        if self._state == "running":
            color = QColor("#FF5C77" if dark else "#C8102E")
        elif self._state == "cancelling":
            color = QColor("#FFB74D" if dark else "#C47000")
        else:
            color = QColor("#5CD68D" if dark else "#147D45")

        center = QPointF(self.width() / 2.0, self.height() / 2.0)
        if self._state in ("running", "cancelling"):
            halo = QColor(color)
            halo.setAlphaF(0.38 * (1.0 - self._pulse))
            painter.setPen(Qt.NoPen)
            painter.setBrush(halo)
            painter.drawEllipse(center, 3.6 + 3.2 * self._pulse, 3.6 + 3.2 * self._pulse)

        painter.setPen(Qt.NoPen)
        painter.setBrush(color)
        painter.drawEllipse(center, 3.6, 3.6)
        painter.end()

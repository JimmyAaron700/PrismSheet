# -*- coding: utf-8 -*-
"""生成现代几何风格的 PrismSheet 多尺寸 ICO，不依赖 Pillow 或运行时 UI。

用法：
    .venv\\Scripts\\python.exe scripts\\make_icon.py [输出路径]
默认输出 assets\\icon.ico；旧 assets\\PrismSheet.ico 不会被修改。
"""

from __future__ import annotations

import os
import struct
import sys
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QBuffer, QIODevice, QPointF, QRectF, Qt  # noqa: E402
from PySide6.QtGui import (  # noqa: E402
    QColor,
    QGuiApplication,
    QImage,
    QLinearGradient,
    QPainter,
    QPen,
    QPolygonF,
)

SIZES = (16, 24, 32, 48, 64, 128, 256)


def render_icon(size: int) -> QImage:
    """绘制棱镜分光与表格网格；所有坐标按目标尺寸缩放。"""
    image = QImage(size, size, QImage.Format_ARGB32)
    image.fill(Qt.transparent)
    painter = QPainter(image)
    painter.setRenderHint(QPainter.Antialiasing, True)
    painter.scale(size / 256.0, size / 256.0)

    # 深靛蓝圆角底板，保证在浅色/深色资源管理器中都有清晰轮廓。
    background = QLinearGradient(24, 12, 232, 244)
    background.setColorAt(0.0, QColor("#312E81"))
    background.setColorAt(1.0, QColor("#111827"))
    painter.setPen(Qt.NoPen)
    painter.setBrush(background)
    painter.drawRoundedRect(QRectF(8, 8, 240, 240), 52, 52)

    # 背后的表格：右侧与底部略亮，小尺寸下仍呈现明确的网格语义。
    grid_pen = QPen(QColor(199, 210, 254, 105), 7, Qt.SolidLine, Qt.RoundCap)
    painter.setPen(grid_pen)
    for x in (86, 150):
        painter.drawLine(QPointF(x, 36), QPointF(x, 220))
    for y in (92, 156, 216):
        painter.drawLine(QPointF(34, y), QPointF(222, y))

    # 入射光束。
    painter.setPen(QPen(QColor("#F8FAFC"), 12, Qt.SolidLine, Qt.RoundCap))
    painter.drawLine(QPointF(26, 112), QPointF(91, 125))

    # 三棱镜：半透明青色填充 + 白色轮廓。
    prism = QPolygonF([QPointF(123, 49), QPointF(66, 174), QPointF(180, 174)])
    prism_fill = QLinearGradient(95, 65, 160, 176)
    prism_fill.setColorAt(0.0, QColor(165, 243, 252, 215))
    prism_fill.setColorAt(1.0, QColor(34, 211, 238, 75))
    painter.setPen(QPen(QColor("#F8FAFC"), 9, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
    painter.setBrush(prism_fill)
    painter.drawPolygon(prism)

    # 折射后的短光束，颜色克制，避免小图标细节过载。
    for color, end in (
        ("#67E8F9", QPointF(226, 111)),
        ("#A7F3D0", QPointF(226, 137)),
        ("#FCD34D", QPointF(226, 163)),
    ):
        painter.setPen(QPen(QColor(color), 9, Qt.SolidLine, Qt.RoundCap))
        painter.drawLine(QPointF(151, 137), end)

    painter.end()
    return image


def png_bytes(image: QImage) -> bytes:
    buffer = QBuffer()
    buffer.open(QIODevice.WriteOnly)
    if not image.save(buffer, "PNG"):
        raise RuntimeError("Qt 无法将图标编码为 PNG")
    return bytes(buffer.data())


def build_ico(path: Path, sizes=SIZES) -> Path:
    app = QGuiApplication.instance() or QGuiApplication([])  # noqa: F841
    images = [(size, png_bytes(render_icon(size))) for size in sizes]
    header = struct.pack("<HHH", 0, 1, len(images))
    offset = 6 + 16 * len(images)
    entries = bytearray()
    blobs = bytearray()
    for size, png in images:
        entries.extend(struct.pack(
            "<BBBBHHII", size % 256, size % 256, 0, 0, 1, 32, len(png), offset
        ))
        blobs.extend(png)
        offset += len(png)

    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(header + entries + blobs)
    return path


def main() -> int:
    root = Path(__file__).resolve().parent.parent
    target = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else root / "assets" / "icon.ico"
    build_ico(target)
    print(f"icon written: {target} ({target.stat().st_size} bytes)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

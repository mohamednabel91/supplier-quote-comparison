"""Small painted marks, drawn in code so the app needs no image files."""

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QLinearGradient, QPainter, QPainterPath, QPen, QPixmap

RATIO = 2


def _canvas(size):
    pixmap = QPixmap(size * RATIO, size * RATIO)
    pixmap.setDevicePixelRatio(RATIO)
    pixmap.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pixmap)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    return pixmap, painter


def logo_pixmap(size=38):
    """Rounded tile with three descending bars: a ranked comparison."""
    pixmap, painter = _canvas(size)
    fill = QLinearGradient(0, 0, size, size)
    fill.setColorAt(0, QColor("#A33A5A"))
    fill.setColorAt(1, QColor("#5E1029"))
    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(fill)
    painter.drawRoundedRect(QRectF(0, 0, size, size), size * 0.28, size * 0.28)
    for row, (length, color) in enumerate(
        ((0.60, "#F7C6D4"), (0.44, "#FFFFFF"), (0.28, "#FFFFFF"))
    ):
        painter.setBrush(QColor(color))
        top = size * (0.24 + row * 0.19)
        painter.drawRoundedRect(
            QRectF(size * 0.20, top, size * length, size * 0.11),
            size * 0.055,
            size * 0.055,
        )
    painter.end()
    return pixmap


def empty_pixmap(size=128):
    """Three stacked quote cards with a green tick on the front one."""
    pixmap, painter = _canvas(size)
    halo = QLinearGradient(0, 0, size, size)
    halo.setColorAt(0, QColor(163, 58, 90, 46))
    halo.setColorAt(1, QColor(116, 29, 55, 30))
    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(halo)
    painter.drawEllipse(QRectF(0, 0, size, size))
    card_w, card_h = size * 0.56, size * 0.34
    for step in (2, 1, 0):
        left = size * 0.22 + step * size * 0.05
        top = size * 0.20 + step * size * 0.15
        painter.setPen(QPen(QColor(116, 29, 55, 150 + step * 0), 1.4))
        painter.setBrush(QColor(255, 255, 255, 235 if step == 0 else 200))
        painter.drawRoundedRect(QRectF(left, top, card_w, card_h), 8, 8)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor(116, 29, 55, 190 if step == 0 else 90))
        painter.drawRoundedRect(QRectF(left + 10, top + 10, card_w * 0.48, 6), 3, 3)
        painter.setBrush(QColor(150, 140, 128, 120))
        painter.drawRoundedRect(QRectF(left + 10, top + 22, card_w * 0.72, 5), 2.5, 2.5)
        painter.drawRoundedRect(QRectF(left + 10, top + 33, card_w * 0.38, 5), 2.5, 2.5)
    badge = QRectF(size * 0.64, size * 0.52, size * 0.24, size * 0.24)
    painter.setPen(QPen(QColor("#FFFFFF"), 2))
    painter.setBrush(QColor("#2F7A4F"))
    painter.drawEllipse(badge)
    painter.setPen(
        QPen(
            QColor("#FFFFFF"),
            2.6,
            Qt.PenStyle.SolidLine,
            Qt.PenCapStyle.RoundCap,
            Qt.PenJoinStyle.RoundJoin,
        )
    )
    cx, cy, unit = badge.center().x(), badge.center().y(), badge.width()
    painter.drawPolyline(
        [
            QPointF(cx - unit * 0.22, cy),
            QPointF(cx - unit * 0.05, cy + unit * 0.17),
            QPointF(cx + unit * 0.24, cy - unit * 0.17),
        ]
    )
    painter.end()
    return pixmap


def sidebar_icon(name, color, size=17):
    """Draw the sidebar controls without depending on system emoji fonts."""
    pixmap, painter = _canvas(size)
    painter.scale(size / 24, size / 24)
    pen = QPen(QColor(color), 1.65)
    pen.setCapStyle(Qt.PenCapStyle.RoundCap)
    pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
    painter.setPen(pen)
    if name == "Light":
        painter.drawEllipse(QRectF(8, 8, 8, 8))
        for _ in range(8):
            painter.drawLine(QPointF(12, 2), QPointF(12, 5))
            painter.translate(12, 12)
            painter.rotate(45)
            painter.translate(-12, -12)
    elif name == "Dark":
        crescent = QPainterPath(QPointF(20, 15))
        crescent.cubicTo(18, 20, 12, 22, 7, 19)
        crescent.cubicTo(1, 15, 3, 7, 9, 4)
        crescent.cubicTo(8, 10, 13, 16, 20, 15)
        crescent.closeSubpath()
        painter.drawPath(crescent)
    else:
        painter.drawEllipse(QRectF(3, 3, 18, 18))
        painter.drawPoint(QPointF(12, 8))
        painter.drawLine(QPointF(12, 11), QPointF(12, 16))
    painter.end()
    return pixmap


def about_link_icon(brand, size=17):
    """Draw compact marks for the three developer links."""
    pixmap, painter = _canvas(size)
    painter.scale(size / 24, size / 24)
    white = QColor("#FFFFFF")
    if brand == "github":
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor("#24292F"))
        painter.drawEllipse(QRectF(1, 1, 22, 22))
        cat = QPainterPath(QPointF(6.5, 11))
        for x, y in ((6, 6.2), (9.4, 7.5), (14.6, 7.5), (18, 6.2), (17.5, 11)):
            cat.lineTo(x, y)
        cat.cubicTo(20, 15, 16.5, 17.2, 14, 17.3)
        cat.lineTo(14.4, 23)
        cat.lineTo(9.6, 23)
        cat.lineTo(10, 17.3)
        cat.cubicTo(6.8, 17.2, 4.5, 14.6, 6.5, 11)
        path = QPen(white, 1.25)
        path.setCapStyle(Qt.PenCapStyle.RoundCap)
        painter.setPen(path)
        tail = QPainterPath(QPointF(10, 20))
        tail.cubicTo(6, 21, 7.5, 17.5, 4.6, 18)
        painter.drawPath(tail)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.fillPath(cat, white)
    elif brand == "linkedin":
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor("#0A66C2"))
        painter.drawRoundedRect(QRectF(1, 1, 22, 22), 4, 4)
        painter.setBrush(white)
        painter.drawEllipse(QRectF(5, 5, 3, 3))
        painter.drawRect(QRectF(5.2, 9, 2.6, 9.7))
        painter.drawRect(QRectF(10, 9, 2.8, 9.7))
        painter.drawRect(QRectF(16.3, 12.4, 2.8, 6.3))
        arch = QPen(white, 2.8)
        arch.setCapStyle(Qt.PenCapStyle.RoundCap)
        painter.setPen(arch)
        painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.drawArc(QRectF(11.4, 10.3, 6.3, 5.5), 0, 180 * 16)
    else:
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor("#741D37"))
        painter.drawEllipse(QRectF(1, 1, 22, 22))
        painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.setPen(QPen(white, 1.25))
        painter.drawEllipse(QRectF(5.2, 5.2, 13.6, 13.6))
        painter.drawEllipse(QRectF(9, 5.2, 6, 13.6))
        painter.drawLine(QPointF(5.4, 12), QPointF(18.6, 12))
    painter.end()
    return pixmap

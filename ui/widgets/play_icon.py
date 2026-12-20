"""The play triangle on the Listen buttons, and the speaker on the Voice Preview button."""
from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QIcon, QPainter, QPen, QPixmap, QPolygonF


def play_icon(color: str = "#2f2f2f") -> QIcon:
    """A play triangle, drawn rather than a text symbol (which screen readers read out
    and which looks like an emoji)."""
    size = 16
    pixmap = QPixmap(size, size)
    pixmap.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pixmap)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(QColor(color))
    painter.drawPolygon(QPolygonF([QPointF(4, 2), QPointF(4, size - 2), QPointF(size - 2, size / 2)]))
    painter.end()
    return QIcon(pixmap)


def speaker_icon(color: str = "#ffffff") -> QIcon:
    """A loudspeaker with two sound waves, drawn like the play triangle (a text symbol would be read out and look like an emoji)."""
    size = 16
    pixmap = QPixmap(size, size)
    pixmap.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pixmap)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(QColor(color))
    painter.drawPolygon(QPolygonF([
        QPointF(1.5, 6), QPointF(4.5, 6), QPointF(8, 2.5), QPointF(8, 13.5), QPointF(4.5, 10), QPointF(1.5, 10),
    ]))
    painter.setBrush(Qt.BrushStyle.NoBrush)
    painter.setPen(QPen(QColor(color), 1.4, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
    painter.drawArc(QRectF(5, 5, 6, 6), -45 * 16, 90 * 16)
    painter.drawArc(QRectF(3, 3, 10, 10), -45 * 16, 90 * 16)
    painter.end()
    return QIcon(pixmap)

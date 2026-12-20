"""The small pictures in the New Area pop-up, one for each kind of area: a drag over some text (Quick Read Area), a
box around a text field (Read Area), and a selected line with Ctrl+C (Clipboard / Selected Text). Drawn by hand, still,
and only decoration: the choice's own name and description are what a screen reader gets."""
from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QFont, QPainter, QPainterPath, QPen, QPolygonF
from PySide6.QtWidgets import QWidget

QUICK, BOX, TEXT = "quick", "box", "text"

WIDTH, HEIGHT = 140, 80  # What they are drawn in; they are shown smaller (SCALE).
SCALE = 0.8
BACKGROUND = QColor("#f4f6f9")
BORDER = QColor("#b9c7d6")
BLUE = QColor("#1a5fb4")
LINE_GREY = QColor("#c4ccd6")
TEXT_GREY = QColor("#6b7684")


class AreaKindPicture(QWidget):
    def __init__(self, kind: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._kind = kind
        self.setFixedSize(round(WIDTH * SCALE), round(HEIGHT * SCALE))
        # A click on it is a click on the choice it sits in.
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.scale(SCALE, SCALE)
        frame = QPainterPath()
        frame.addRoundedRect(QRectF(0.5, 0.5, WIDTH - 1, HEIGHT - 1), 6, 6)
        painter.setClipPath(frame)
        painter.fillRect(QRectF(0, 0, WIDTH, HEIGHT), BACKGROUND)
        {QUICK: self._draw_quick, BOX: self._draw_box, TEXT: self._draw_text}[self._kind](painter)
        painter.setClipping(False)
        painter.setPen(QPen(BORDER, 1))
        painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.drawPath(frame)

    @staticmethod
    def _bars(painter: QPainter, color: QColor, bars: list[tuple[float, float, float, float]], radius: float = 3) -> None:
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(color)
        for x, y, width, height in bars:
            painter.drawRoundedRect(QRectF(x, y, width, height), radius, radius)

    def _draw_quick(self, painter: QPainter) -> None:
        """Lines of text, a box dragged out over one of them, and the cursor at its corner."""
        self._bars(painter, LINE_GREY, [(14, 12, 96, 6), (14, 24, 80, 6), (14, 36, 104, 6), (14, 48, 70, 6), (14, 60, 90, 6)])
        fill = QColor(BLUE)
        fill.setAlpha(46)
        painter.setPen(QPen(BLUE, 1.5))
        painter.setBrush(fill)
        painter.drawRect(QRectF(10, 32, 112, 16))
        painter.save()
        painter.translate(118, 46)
        painter.setPen(QPen(Qt.GlobalColor.white, 1))
        painter.setBrush(Qt.GlobalColor.black)
        painter.drawPolygon(
            QPolygonF([QPointF(*point) for point in ((0, 0), (0, 13), (3.5, 10), (6, 15.5), (8.5, 14.3), (6, 9), (10.5, 9))])
        )
        painter.restore()

    def _draw_box(self, painter: QPainter) -> None:
        """The text of a game, and the box around it that stays where it is, with a square at each corner."""
        self._bars(painter, TEXT_GREY, [(24, 23, 64, 5), (24, 33, 92, 5), (24, 43, 74, 5), (24, 53, 40, 5)], 2.5)
        painter.setPen(QPen(BLUE, 2))
        painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.drawRect(QRectF(10, 8, 120, 64))
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(BLUE)
        for x, y in ((7, 5), (127, 5), (7, 69), (127, 69)):
            painter.drawRect(QRectF(x, y, 6, 6))

    def _draw_text(self, painter: QPainter) -> None:
        """Some text with a line selected, and Ctrl+C under it."""
        self._bars(painter, LINE_GREY, [(10, 9, 112, 6), (10, 35, 96, 6)])
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(BLUE)
        painter.drawRect(QRectF(6, 18, 124, 12))
        self._bars(painter, QColor("white"), [(10, 21.5, 108, 5)], 2.5)
        key = QRectF(42, 46, 56, 24)
        painter.setPen(QPen(QColor("#8a8a8a"), 1.5))
        painter.setBrush(QColor("white"))
        painter.drawRoundedRect(key, 4, 4)
        # The words are drawn at their real size, not scaled down with the picture, so the letters stay sharp.
        shown = painter.transform().mapRect(key)
        painter.save()
        painter.resetTransform()
        font = QFont(painter.font())
        font.setPixelSize(round(shown.height() * 0.45))
        font.setBold(True)
        painter.setFont(font)
        painter.setPen(QColor("#222222"))
        painter.drawText(shown, Qt.AlignmentFlag.AlignCenter, "Ctrl+C")
        painter.restore()

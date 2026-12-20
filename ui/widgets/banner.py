"""A short message on the screen that doesn't take the focus or the mouse (a game keeps both): "Hotkeys On"."""
from PySide6.QtCore import QPoint, Qt, QTimer
from PySide6.QtGui import QColor, QFont, QFontMetrics, QGuiApplication, QPainter
from PySide6.QtWidgets import QWidget

SHOWN_MS = 1600
MIN_BRIGHTNESS = 20
# Where the user wants notices: the middle of the bar's top edge, in screen pixels, or None for the usual place.
position: tuple[int, int] | None = None
# How bright notifications are, in percent (a dimmer one is easier on the eyes over a bright game).
brightness = 100


def set_brightness(percent: int) -> None:
    global brightness
    brightness = min(max(percent, MIN_BRIGHTNESS), 100)


def set_position(point: tuple[int, int] | None) -> None:
    global position
    position = point


class Banner(QWidget):
    """The message is drawn, not set as the text of a label: a screen reader finds no words in it. That is on purpose. The bar mostly comes up
    while something is being read ("Reading...", "Hotkeys On"), and a screen reader speaking it too would talk over the voice."""

    def __init__(self) -> None:
        super().__init__(
            None,
            Qt.WindowType.Tool
            | Qt.WindowType.FramelessWindowHint
            | Qt.WindowType.WindowStaysOnTopHint
            | Qt.WindowType.WindowTransparentForInput
            | Qt.WindowType.WindowDoesNotAcceptFocus,
        )
        self.setAttribute(Qt.WidgetAttribute.WA_ShowWithoutActivating)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
        self._text = ""
        self._color = "#ffffff"
        font = QFont()
        font.setPixelSize(22)
        font.setBold(True)
        self.setFont(font)
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.timeout.connect(self.hide)

    def text(self) -> str:
        return self._text

    def show_message(self, text: str, color: str) -> None:
        """The text on a dark bar at the top middle of the main screen, for a moment."""
        self.show_text(text, color)
        self._timer.start(SHOWN_MS)

    def show_text(self, text: str, color: str, top: int = 40) -> None:
        """The same bar, staying until hide() is called."""
        self._timer.stop()
        self._text = text
        self._color = color
        metrics = QFontMetrics(self.font())
        self.resize(metrics.horizontalAdvance(text) + 56, metrics.height() + 20)
        self.setWindowOpacity(brightness / 100)
        screen = QGuiApplication.screenAt(QPoint(*position)) if position is not None else None
        if position is not None and screen is not None:
            self.move(position[0] - self.width() // 2, position[1])
        elif (screen := QGuiApplication.primaryScreen()) is not None:
            area = screen.availableGeometry()
            self.move(area.center().x() - self.width() // 2, area.top() + top)
        self.update()
        self.show()
        self.raise_()

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor(30, 30, 30, 225))
        painter.drawRoundedRect(self.rect(), 10, 10)
        painter.setPen(QColor(self._color))
        painter.drawText(self.rect(), Qt.AlignmentFlag.AlignCenter, self._text)

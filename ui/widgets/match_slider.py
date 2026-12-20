"""The slider for how much the screen must match the picture, drawn like a volume bar: the fill is how much it matches
right now, and the handle is how much it must match. When the fill reaches the handle, it triggers."""
from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QPainter, QPen
from PySide6.QtWidgets import QSlider, QStyle, QStyleOptionSlider, QWidget

TRACK_HEIGHT = 10
HANDLE_SIZE = 18
TRACK_COLOR = QColor("#dde3ea")
BORDER_COLOR = QColor("#9aa7b5")
HANDLE_COLOR = QColor("#1a5fb4")


class MatchSlider(QSlider):
    """A normal slider (so keys, the mouse and screen readers work as for any slider) that is only painted differently.
    set_current(percent, color) sets the fill; percent is 0 to 100, or None for an empty bar."""

    def __init__(self, step: int, parent: QWidget | None = None) -> None:
        super().__init__(Qt.Orientation.Horizontal, parent)
        self._step = step  # How many percent one step of the slider is.
        self._current: float | None = None
        self._color = QColor("#9aa0a6")
        self.setFixedHeight(HANDLE_SIZE + 4)
        self.setTickPosition(QSlider.TickPosition.NoTicks)

    def set_current(self, percent: float | None, color: str = "#9aa0a6") -> None:
        if percent != self._current or QColor(color) != self._color:
            self._current = percent
            self._color = QColor(color)
            self.update()

    def _x_for_steps(self, steps: float, left: float, right: float) -> float:
        low, high = self.minimum(), self.maximum()
        steps = min(max(steps, low), high)
        return left + (right - left) * (steps - low) / (high - low)

    def paintEvent(self, _event) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        options = QStyleOptionSlider()
        self.initStyleOption(options)
        groove = self.style().subControlRect(QStyle.ComplexControl.CC_Slider, options, QStyle.SubControl.SC_SliderGroove, self)
        half = HANDLE_SIZE / 2
        left, right = groove.left() + half, groove.right() + 1 - half
        middle = self.height() / 2
        track = QRectF(left - half, middle - TRACK_HEIGHT / 2, right - left + HANDLE_SIZE, TRACK_HEIGHT)
        painter.setPen(BORDER_COLOR)
        painter.setBrush(TRACK_COLOR)
        painter.drawRoundedRect(track, TRACK_HEIGHT / 2, TRACK_HEIGHT / 2)
        if self._current:
            # The fill ends where the same percent would put the handle.
            end = self._x_for_steps(self._current / self._step, left, right)
            fill = QRectF(track.left() + 1, track.top() + 1, max(end - track.left() - 1, 0), TRACK_HEIGHT - 2)
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(self._color)
            painter.drawRoundedRect(fill, (TRACK_HEIGHT - 2) / 2, (TRACK_HEIGHT - 2) / 2)
        # The handle: how much it must match.
        center = QPointF(self._x_for_steps(self.value(), left, right), middle)
        painter.setPen(QPen(QColor("#000000") if self.hasFocus() else HANDLE_COLOR, 2))
        painter.setBrush(QColor("#ffffff"))
        painter.drawEllipse(center, half - 1, half - 1)

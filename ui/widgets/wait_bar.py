"""A small hand-drawn bar that fills up, or slides a block across while the wait has no known length."""
from PySide6.QtCore import QRect, QSize, QTimer
from PySide6.QtGui import QColor, QPainter
from PySide6.QtWidgets import QWidget

WAIT_BAR_SIZE = QSize(80, 10)
WAIT_BAR_EMPTY = "#dde3ea"
WAIT_BAR_FILLED = "#3a7bd5"
WAIT_BAR_BORDER = "#9aa7b5"
# While busy (a wait of unknown length), a block this share of the bar's width slides across it.
BUSY_BLOCK_SHARE = 0.3
BUSY_STEP_MS = 30
# The bar of a download (Add-ons, Add Voices).
DOWNLOAD_BAR_SIZE = QSize(88, 10)
DOWNLOAD_BAR_FILLED = "#2e9e4f"


class WaitBar(QWidget):
    """A small bar that fills up (a wait counting down, a download). Drawn
    by hand rather than a QProgressBar on purpose: screen readers beep on
    every progress bar update, which would be constant noise. Whatever
    uses it says the same news as text."""

    def __init__(self, parent: QWidget, size: QSize = WAIT_BAR_SIZE, filled: str = WAIT_BAR_FILLED) -> None:
        super().__init__(parent)
        self.setFixedSize(size)
        self._filled = filled
        self._fraction: float | None = None
        self._busy = False
        self._busy_position = 0.0
        self._busy_timer = QTimer(self)
        self._busy_timer.setInterval(BUSY_STEP_MS)
        self._busy_timer.timeout.connect(self._advance_busy)

    def set_fraction(self, fraction: float | None) -> None:
        if fraction != self._fraction:
            self._fraction = fraction
            self.update()

    def set_busy(self, busy: bool) -> None:
        """Show a block sliding back and forth, for a wait whose length isn't known."""
        if busy == self._busy:
            return
        self._busy = busy
        if busy:
            self._busy_timer.start()
        else:
            self._busy_timer.stop()
        self.update()

    def _advance_busy(self) -> None:
        self._busy_position = (self._busy_position + 0.03) % 2.0
        self.update()

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        painter.fillRect(self.rect(), QColor(WAIT_BAR_EMPTY))
        if self._busy:
            block = round(self.width() * BUSY_BLOCK_SHARE)
            # 0 to 1 and back again.
            travel = self._busy_position if self._busy_position <= 1.0 else 2.0 - self._busy_position
            left = round((self.width() - block) * travel)
            painter.fillRect(QRect(left, 0, block, self.height()), QColor(self._filled))
        elif self._fraction:
            filled = self.rect().adjusted(0, 0, -round(self.width() * (1 - self._fraction)), 0)
            painter.fillRect(filled, QColor(self._filled))
        painter.setPen(QColor(WAIT_BAR_BORDER))
        painter.drawRect(self.rect().adjusted(0, 0, -1, -1))

"""Hover hints for the rows of a table that wait a moment before showing, so they don't pop up over every row the
mouse passes. Qt shows the hint of the next row at once when one has just been shown; this holds each back."""
from PySide6.QtCore import QEvent, QObject, QPoint, QTimer
from PySide6.QtGui import QHelpEvent
from PySide6.QtWidgets import QTableWidget, QToolTip

# How long the mouse rests on a row, after Qt's own wait, before its hint shows.
EXTRA_DELAY_MS = 700

_LEAVING = (
    QEvent.Type.MouseMove,
    QEvent.Type.Leave,
    QEvent.Type.Wheel,
    QEvent.Type.MouseButtonPress,
    QEvent.Type.KeyPress,
)


class DelayedToolTips(QObject):
    def __init__(self, table: QTableWidget, delay_ms: int = EXTRA_DELAY_MS) -> None:
        super().__init__(table)
        self._table = table
        self._text = ""
        self._where = QPoint()
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.setInterval(delay_ms)
        self._timer.timeout.connect(self._show)
        table.viewport().installEventFilter(self)

    def _show(self) -> None:
        if self._text:
            QToolTip.showText(self._where, self._text, self._table.viewport())

    def eventFilter(self, watched, event) -> bool:
        kind = event.type()
        if kind == QEvent.Type.ToolTip and isinstance(event, QHelpEvent):
            item = self._table.itemAt(event.pos())
            text = item.toolTip() if item is not None else ""
            if text and text != self._text:
                QToolTip.hideText()
            self._text = text
            self._where = event.globalPos()
            if text:
                self._timer.start()
            return True  # Qt's own hint is not shown: this one is, after the extra wait.
        if kind in _LEAVING:
            self._timer.stop()
            self._text = ""
            QToolTip.hideText()
        return super().eventFilter(watched, event)

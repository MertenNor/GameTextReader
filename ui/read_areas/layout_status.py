"""A short notice like "Layout Saved." in the button row of the Read Areas tab. It is empty the rest of the time:
the loaded layout's name is in the window's title bar."""
from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent
from PySide6.QtWidgets import QLabel, QWidget
from ui.constants import SUCCESS_TEXT_STYLE

# How long a notice like "Layout Saved." shows.
NOTICE_SHOWN_MS = 1500
NOTICE_STYLE = SUCCESS_TEXT_STYLE


class LayoutStatus(QLabel):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__("", parent)
        self.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._restore_timer = QTimer(self)
        self._restore_timer.setSingleShot(True)
        self._restore_timer.timeout.connect(self._clear)

    def show_saved(self) -> None:
        """Brief feedback that a save worked."""
        self.setText("Layout Saved.")
        self.setStyleSheet(NOTICE_STYLE)
        self._restore_timer.start(NOTICE_SHOWN_MS)
        # The label is gone in a moment, so a screen reader is told directly.
        QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, "Layout saved"))

    def _clear(self) -> None:
        self.setText("")
        self.setStyleSheet("")

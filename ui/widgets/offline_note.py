"""A short red line for the pages that need the internet: shown while there is no connection, hidden when there is. Every note
listens to one shared watcher that looks at the connection now and then (see services/system/connectivity.py). Nothing is said
out loud when the connection comes back; going offline is said once to a screen reader."""
import threading

from PySide6.QtCore import QObject, QTimer, Signal
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent
from PySide6.QtWidgets import QLabel, QWidget

from services.system import connectivity
from ui.constants import ERROR_TEXT_STYLE

CHECK_EVERY_MS = 30_000
FIRST_CHECK_MS = 4_000  # A little after the window is up, so the start is never slowed.


class _Watcher(QObject):
    changed = Signal(bool)  # Whether there is a connection, when it is not the same as the last look.
    _looked = Signal(bool)

    def __init__(self) -> None:
        super().__init__()
        self.connected = True
        self._busy = False
        self._looked.connect(self._on_looked)
        self._timer = QTimer(self)
        self._timer.timeout.connect(self.look)
        self._timer.start(CHECK_EVERY_MS)
        QTimer.singleShot(FIRST_CHECK_MS, self.look)

    def look(self) -> None:
        if self._busy:
            return
        self._busy = True

        def work() -> None:
            result = connectivity.check()  # Can take a few seconds without a connection: not on the window's thread.
            try:
                self._looked.emit(result)
            except RuntimeError:
                pass  # The program was closed meanwhile.

        threading.Thread(target=work, daemon=True).start()

    def _on_looked(self, connected: bool) -> None:
        self._busy = False
        if connected != self.connected:
            self.connected = connected
            self.changed.emit(connected)


_watcher: _Watcher | None = None


def watcher() -> _Watcher:
    """The one shared watcher (made the first time a note is made, after the application exists)."""
    global _watcher
    if _watcher is None:
        _watcher = _Watcher()
    return _watcher


class OfflineNote(QLabel):
    def __init__(self, text: str, parent: QWidget | None = None) -> None:
        super().__init__(text, parent)
        self._text = text
        self.setWordWrap(True)
        self.setStyleSheet(ERROR_TEXT_STYLE + " background: transparent;")
        self.setAccessibleName(text)
        shared = watcher()
        self.setVisible(not shared.connected)
        shared.changed.connect(self._on_changed)

    def _on_changed(self, connected: bool) -> None:
        self.setVisible(not connected)
        if not connected:
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, self._text))

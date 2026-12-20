"""The window that downloads a new version of the program and checks it. The work is in services/system/self_update_service.py.
Accepted: the new file is ready (see `path`); the caller then closes the program so the helper can swap the files."""
import threading

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent
from PySide6.QtWidgets import QDialog, QHBoxLayout, QLabel, QProgressBar, QPushButton, QVBoxLayout, QWidget

from constants import APP_TITLE
from services.addons.addon_service import Cancelled
from services.system import app_update_service, self_update_service
from ui.constants import ERROR_TEXT_STYLE


class AppUpdateDialog(QDialog):
    _progress = Signal(float)
    _finished = Signal(str, str)  # (path, "") when it worked, else ("", why not); ("", "cancelled") when the person cancelled.

    def __init__(self, release: app_update_service.Release, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.path = ""
        self._cancelled = False
        self._running = True
        self.setWindowTitle("Update")
        self.setModal(True)
        self.resize(420, 150)
        column = QVBoxLayout(self)
        self._words = QLabel(f"Downloading {APP_TITLE} {release.version}...", self)
        self._words.setWordWrap(True)
        self._words.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        column.addWidget(self._words)
        self._bar = QProgressBar(self)
        self._bar.setRange(0, 100)
        self._bar.setAccessibleName("Download progress")
        column.addWidget(self._bar)
        row = QHBoxLayout()
        row.addStretch()
        self._cancel = QPushButton("Cancel", self)
        self._cancel.setAutoDefault(False)
        self._cancel.clicked.connect(self.reject)
        row.addWidget(self._cancel)
        column.addLayout(row)
        self._progress.connect(lambda fraction: self._bar.setValue(int(fraction * 100)))
        self._finished.connect(self._on_finished)

        def work() -> None:
            try:
                path = self_update_service.download(release, self._progress.emit, lambda: self._cancelled)
                result = (path, "")
            except Cancelled:
                result = ("", "cancelled")
            except (OSError, ValueError) as error:
                result = ("", str(error))
            try:
                self._finished.emit(*result)
            except RuntimeError:
                pass  # The window was closed meanwhile.

        threading.Thread(target=work, daemon=True).start()

    def _on_finished(self, path: str, problem: str) -> None:
        self._running = False
        if path:
            self.path = path
            self.accept()
            return
        if problem == "cancelled":
            super().reject()
            return
        self._words.setStyleSheet(ERROR_TEXT_STYLE)
        self._words.setText(f"The update was not installed. {problem}")
        self._bar.hide()
        self._cancel.setText("Close")
        self._cancel.setFocus()
        QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self._words, self._words.text()))

    def reject(self) -> None:
        """Cancel (or Escape): stops the download. Once it has failed this just closes."""
        if self._running:
            self._cancelled = True
            self._cancel.setEnabled(False)
            self._words.setText("Cancelling...")
            return
        super().reject()

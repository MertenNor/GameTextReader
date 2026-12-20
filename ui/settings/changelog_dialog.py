"""The Changelog window: what changed in each released version of the app, read from its releases on GitHub."""
import threading

from PySide6.QtCore import QUrl, Signal
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import QDialog, QHBoxLayout, QLabel, QPushButton, QTextBrowser, QVBoxLayout, QWidget

from constants import APP_TITLE, APP_VERSION, RELEASES_URL
from services.system import app_update_service, web
from ui.settings.release_notes_view import show_markdown


class ChangelogDialog(QDialog):
    _loaded = Signal(object, str)  # The releases (or None) and a message when they couldn't be read.

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(f"{APP_TITLE} - Changelog")
        self.resize(560, 480)
        layout = QVBoxLayout(self)
        self._heading = QLabel(f"You have version {APP_VERSION}.", self)
        self._heading.setStyleSheet("font-weight: bold;")
        layout.addWidget(self._heading)
        self._text = QTextBrowser(self)
        self._text.setAccessibleName("Changelog")
        self._text.setOpenExternalLinks(True)
        # A read-only text field you can click in, select from and scroll with the keyboard, in the same look as the
        # update pop-up.
        self._text.setStyleSheet("QTextBrowser { background-color: #f0f0f0; border: 1px solid #adadad; padding: 6px; }")
        self._text.setPlainText("Loading...")
        layout.addWidget(self._text, 1)
        buttons = QHBoxLayout()
        download = QPushButton("Go to Download Page on GitHub", self)
        download.setAccessibleDescription("Open the page with the newest version, in your web browser")
        download.clicked.connect(lambda: QDesktopServices.openUrl(QUrl(RELEASES_URL)))
        buttons.addWidget(download)
        buttons.addStretch()
        close = QPushButton("Close", self)
        close.setDefault(True)
        close.clicked.connect(self.accept)
        buttons.addWidget(close)
        layout.addLayout(buttons)
        self._loaded.connect(self._show)
        threading.Thread(target=self._load, daemon=True).start()
        self._text.setFocus()

    def _load(self) -> None:
        try:
            self._loaded.emit(app_update_service.releases(), "")
        except OSError as error:
            self._loaded.emit(None, f"Couldn't read the changelog{web.explain(error)}. Check your internet connection.")

    def _show(self, found, message: str) -> None:
        if found is None:
            self._text.setPlainText(message)
            return
        if not found:
            self._text.setPlainText("No versions have been released yet.")
            return
        parts = []
        for release in found:
            mark = "  (the version you have)" if release.version == APP_VERSION else ""
            when = f" - {release.date}" if release.date else ""
            notes = release.notes or "No notes."
            parts.append(f"## {release.name}\n\nVersion {release.version}{when}{mark}\n\n{notes}")
        show_markdown(self._text, "\n\n---\n\n".join(parts))
        self._text.verticalScrollBar().setValue(0)

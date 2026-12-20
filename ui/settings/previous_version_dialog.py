"""The question asked once when the data folder has files of the previous version: convert them, or start fresh. The work is
in services/system/previous_version.py."""
import html
import os
import re

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QDialog, QHBoxLayout, QLabel, QMessageBox, QPushButton, QVBoxLayout

from constants import APP_DOCUMENTS_DIR, APP_TITLE
from services.system import previous_version

_HEADING = "Files from an earlier GameTextReader version were found"


class PreviousVersionDialog(QDialog):
    """After Accepted, `convert` says which button was pressed. Closing it chooses nothing."""

    def __init__(self) -> None:
        super().__init__()
        self.convert = False
        self.setWindowTitle(APP_TITLE)
        backup = os.path.join(APP_DOCUMENTS_DIR, previous_version.BACKUP_NAME)  # The real place, wherever the data folder is.
        parts = [
            "This new version saves its <b>settings</b> and <b>layouts</b> differently,<br>so your <b>old files</b> and settings need to be <b>converted</b>.",
            f"Your <b>old files</b> will be moved to:<br><b>{html.escape(backup)}</b>",
            "<b>Note:</b> the old version won't find its settings or layouts<br>automatically after this change.",
        ]
        explained = (
            "<b>Convert My Files:</b> copies your layouts, hotkeys and settings into this version.<br>"
            "<b>Start Fresh:</b> begins with nothing. Your <b>old files</b> stay in the <b>backup</b>."
        )
        # The same words without the markup, for a screen reader.
        spoken = " ".join([_HEADING + ".", *parts, explained]).replace("<br>", " ")
        self.setAccessibleDescription(html.unescape(re.sub(r"</?b>", "", spoken)))
        column = QVBoxLayout(self)
        column.setContentsMargins(20, 18, 20, 16)
        column.setSpacing(12)
        heading = QLabel(_HEADING, self)
        heading.setStyleSheet("font-weight: bold; font-size: 15px;")
        column.addWidget(heading)
        for words in parts:
            column.addWidget(QLabel(words, self))  # The markup in it makes Qt show it as rich text.
        buttons = QHBoxLayout()
        buttons.addStretch()
        convert = QPushButton("Convert My Files", self)
        convert.setDefault(True)
        convert.clicked.connect(self._on_convert)
        buttons.addWidget(convert)
        fresh = QPushButton("Start Fresh", self)
        fresh.clicked.connect(self.accept)
        buttons.addWidget(fresh)
        column.addLayout(buttons)
        small = QLabel(explained, self)
        small.setStyleSheet("color: #555555;")
        column.addWidget(small, 0, Qt.AlignmentFlag.AlignRight)
        convert.setFocus()

    def _on_convert(self) -> None:
        self.convert = True
        self.accept()


def handle_previous_version() -> bool:
    """Asks about the previous version's files when there are any, and does what was chosen. False: the window was closed
    without choosing, so nothing was touched and the program should not start (it asks again next time)."""
    if not previous_version.found():
        return True
    dialog = PreviousVersionDialog()
    if dialog.exec() != QDialog.DialogCode.Accepted:
        return False
    result = previous_version.move_to_backup()
    if dialog.convert:
        previous_version.convert(result)
    if dialog.convert or result.problems:
        count = result.layouts
        lines = [f"{count} layout{'s' if count != 1 else ''} converted. You find them in My Layouts."] if dialog.convert else []
        for title, items in (("Could not be done", result.problems), ("Not carried over", result.notes)):
            if items:
                shown = items[:12] + ([f"and {len(items) - 12} more, see the log"] if len(items) > 12 else [])
                lines.append(f"{title}:\n" + "\n".join(f"  • {item}" for item in shown))
        QMessageBox.information(None, APP_TITLE, "\n\n".join(lines))
    return True

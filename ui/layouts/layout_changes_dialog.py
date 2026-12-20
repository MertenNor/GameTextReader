"""The window that shows what changed between two versions of a layout: "Version 1 -> 2", the old one on the left and the new one on the
right, part by part, with what was added or removed marked. The work is in services/layouts/layout_compare_service.py."""
import html
import json
import os
import tempfile
import threading

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import QDialog, QFrame, QHBoxLayout, QLabel, QPushButton, QScrollArea, QVBoxLayout, QWidget

from services.layouts import layout_catalog_service, layout_compare_service
from services.layouts.layout_catalog_service import CatalogEntry
from services.layouts.layout_compare_service import Comparison, Line, Section
from ui.constants import ERROR_TEXT_STYLE, SECONDARY_TEXT_STYLE

STATUS_STYLE = {
    "Updated": "background-color: #fdf0d5; color: #8a5a00;",
    "New": "background-color: #dff3e4; color: #1b7a34;",
    "Removed": "background-color: #fbe0e0; color: #a02020;",
}


def _lines_html(lines: list[Line], empty: str) -> str:
    """The lines of one column: one that was removed in red with a minus, one that was added in green with a plus, the rest grey."""
    if not lines:
        return f'<span style="color:#888">{html.escape(empty)}</span>'
    parts = []
    for line in lines:
        text = html.escape(line.text)
        if line.mark == "removed":
            parts.append(f'<span style="color:#a02020">− Removed: {text}</span>')
        elif line.mark == "added":
            parts.append(f'<span style="color:#1b7a34">+ Added: {text}</span>')
        else:
            parts.append(f'<span style="color:#555">{text}</span>')
    return "<br>".join(parts)


class LayoutChangesDialog(QDialog):
    """Reads the old version (the file the layout had when it was downloaded) and the new one, and shows the differences."""

    _ready = Signal(object, str)  # The comparison (or None), and an error in words.

    def __init__(self, parent: QWidget | None, old_path: str, have: int, entry: CatalogEntry) -> None:
        super().__init__(parent)
        self.setWindowTitle(f"What Changed in {entry.name}")
        self.resize(900, 640)
        self._ready.connect(self._show)
        outer = QVBoxLayout(self)
        self._title = QLabel(f"Version {have}  →  {entry.version}", self)
        self._title.setStyleSheet("font-size: 20px; font-weight: bold;")
        outer.addWidget(self._title)
        self._summary = QLabel("Reading both versions...", self)
        self._summary.setStyleSheet(SECONDARY_TEXT_STYLE)
        self._summary.setWordWrap(True)
        outer.addWidget(self._summary)

        heads = QHBoxLayout()
        for text in (f"Version {have} (what you have)", f"Version {entry.version} (new)"):
            head = QLabel(text, self)
            head.setStyleSheet("font-weight: bold; font-size: 13px;")
            heads.addWidget(head, 1)
        outer.addLayout(heads)

        self._scroll = QScrollArea(self)
        self._scroll.setWidgetResizable(True)
        self._scroll.setFrameShape(QFrame.Shape.NoFrame)
        self._body = QWidget()
        self._column = QVBoxLayout(self._body)
        self._column.setAlignment(Qt.AlignmentFlag.AlignTop)
        self._scroll.setWidget(self._body)
        outer.addWidget(self._scroll, 1)
        close = QPushButton("Close", self)
        close.clicked.connect(self.accept)
        row = QHBoxLayout()
        row.addStretch()
        row.addWidget(close)
        outer.addLayout(row)
        close.setFocus()

        threading.Thread(target=self._read, args=(old_path, have, entry), daemon=True).start()

    def _read(self, old_path: str, have: int, entry: CatalogEntry) -> None:
        """Away from the window: the new version is downloaded (and checked against its checksum). The old one is the version kept on
        GitHub when there is one, else the file you have."""
        try:
            with tempfile.TemporaryDirectory() as folder:
                new_file = layout_catalog_service.download(entry, os.path.join(folder, "new.json"), version=entry.version)
                try:
                    old_file = layout_catalog_service.download(entry, os.path.join(folder, "old.json"), version=have)
                except OSError:
                    old_file = old_path
                with open(old_file, encoding="utf-8") as handle:
                    old = json.load(handle)
                with open(new_file, encoding="utf-8") as handle:
                    new = json.load(handle)
            self._ready.emit(layout_compare_service.compare(old, new, have, entry.version), "")
        except (OSError, ValueError) as error:
            self._ready.emit(None, f"Couldn't read the versions: {error}")

    def _show(self, comparison: Comparison | None, error: str) -> None:
        if comparison is None:
            self._summary.setText(error)
            self._summary.setStyleSheet(ERROR_TEXT_STYLE)
            return
        changed = comparison.changed()
        self._summary.setText(
            f"{len(changed)} part{'s' if len(changed) != 1 else ''} changed." if changed else "Nothing in the layout changed (the words about it may have)."
        )
        for section in changed:
            self._column.addWidget(self._section(section))
        same = comparison.same()
        if same:
            note = QLabel("Not changed: " + ", ".join(section.title for section in same), self._body)
            note.setStyleSheet(SECONDARY_TEXT_STYLE)
            note.setWordWrap(True)
            self._column.addWidget(note)

    def _section(self, section: Section) -> QWidget:
        box = QFrame(self._body)
        box.setStyleSheet("QFrame#changeBox { background: #ffffff; border: 1px solid #b9c7d6; border-radius: 8px; }")
        box.setObjectName("changeBox")
        column = QVBoxLayout(box)
        title_row = QHBoxLayout()
        title = QLabel(section.title, box)
        title.setStyleSheet("font-size: 15px; font-weight: bold; background: transparent;")
        title_row.addWidget(title)
        status = QLabel(section.status, box)
        status.setStyleSheet(f"{STATUS_STYLE.get(section.status, '')} border-radius: 8px; padding: 1px 8px; font-size: 11px; font-weight: bold;")
        title_row.addWidget(status)
        title_row.addStretch()
        column.addLayout(title_row)
        sides = QHBoxLayout()
        sides.setSpacing(16)
        for lines, empty in ((section.old, "Nothing"), (section.new, "Nothing")):
            words = QLabel(_lines_html(lines, empty), box)
            words.setTextFormat(Qt.TextFormat.RichText)
            words.setWordWrap(True)
            words.setAlignment(Qt.AlignmentFlag.AlignTop)
            words.setStyleSheet("background: transparent;")
            sides.addWidget(words, 1)
        column.addLayout(sides)
        box.setAccessibleName(f"{section.title}: {section.status}")
        return box

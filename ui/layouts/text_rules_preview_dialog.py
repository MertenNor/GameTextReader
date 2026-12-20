"""A layout's Text Rules, in full: its Text Replacement rules (what is found, and what it is read as), its list of ignored words, and
which Text Filters are on. It only shows what the layout's entry says."""
from PySide6.QtCore import Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QAbstractItemView,
    QDialog,
    QHeaderView,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from services.layouts.layout_catalog_service import CatalogEntry
from ui.constants import TABLE_HEADER_STYLE


class TextRulesPreviewDialog(QDialog):
    def __init__(self, entry: CatalogEntry, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(f"Text Rules: {entry.name}")
        self.resize(640, 620)
        detail = entry.text_rules_detail
        layout = QVBoxLayout(self)

        if entry.text_rules_note:
            note = QLabel(entry.text_rules_note, self)
            note.setWordWrap(True)
            layout.addWidget(note)

        words = detail.get("ignored_words", [])
        layout.addWidget(self._heading(f"Ignored Words ({len(words)}): never read aloud"))
        word_list = QListWidget(self)
        word_list.setAccessibleName("Ignored words")
        word_list.addItems(words)
        if not words:
            empty_word = QListWidgetItem("This layout has no ignored words.")
            empty_word.setForeground(QColor("#777777"))
            word_list.addItem(empty_word)
        word_list.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        word_list.setMaximumHeight(96)  # A few lines; it scrolls when there are more words.
        layout.addWidget(word_list)

        filters = detail.get("filters", [])
        layout.addWidget(self._heading("Text Filters that are on"))
        layout.addWidget(QLabel("\n".join(f"• {line}" for line in filters) if filters else "None", self))

        replacements = detail.get("replacements", [])
        layout.addWidget(self._heading(f"Text Replacement ({len(replacements)} rule{'s' if len(replacements) != 1 else ''})"))
        table = QTableWidget(len(replacements), 2, self)
        table.setAccessibleName("Text Replacement rules")
        table.setHorizontalHeaderLabels(["Finds", "Reads it as"])
        table.verticalHeader().hide()
        table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        table.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        table.horizontalHeader().setStyleSheet(TABLE_HEADER_STYLE)
        table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        for row, (find, replace) in enumerate(replacements):
            table.setItem(row, 0, QTableWidgetItem(find))
            table.setItem(row, 1, QTableWidgetItem(replace or "(left out)"))
        if not replacements:
            # Nothing to list: the empty field says so.
            table.setRowCount(1)
            table.setSpan(0, 0, 1, 2)
            empty = QTableWidgetItem("This layout has no Text Replacement rules.")
            empty.setForeground(QColor("#777777"))
            table.setItem(0, 0, empty)
        layout.addWidget(table, 1)

        close = QPushButton("Close", self)
        close.setDefault(True)
        close.clicked.connect(self.accept)
        layout.addWidget(close, 0, Qt.AlignmentFlag.AlignRight)

    def _heading(self, text: str) -> QLabel:
        label = QLabel(text, self)
        label.setStyleSheet("font-weight: bold; font-size: 13px; margin-top: 6px;")
        return label

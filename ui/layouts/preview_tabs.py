"""The picture of a layout as the Layout Browser will show it, in two tabs: Page (the side panel) and Tile (the tile in the list). The Submit
window and the Reviewer both use it. It only draws the entry it is given."""
import dataclasses

from PySide6.QtCore import Qt, QTimer
from PySide6.QtWidgets import QLabel, QTabWidget, QVBoxLayout, QWidget

from services.layouts.layout_catalog_service import CatalogEntry
from ui.constants import SECONDARY_TEXT_STYLE
from ui.layouts.description_editor import SHORT_PLACEHOLDER
from ui.layouts.layout_browser_page import LayoutCard, LayoutPanel


class PreviewTabs(QWidget):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        column = QVBoxLayout(self)
        column.setContentsMargins(0, 0, 0, 0)
        column.setSpacing(4)
        # Page: the side panel, with every part of it open. Tile: the tile in the list of layouts.
        self.panel = LayoutPanel(self, None, lambda: (None, 100), preview=True)
        self.panel.setMinimumWidth(500)
        self._tabs = QTabWidget(self)
        self._tabs.addTab(self.panel, "Page")
        tile_page = QWidget(self)
        tile_column = QVBoxLayout(tile_page)
        tile_column.setContentsMargins(12, 12, 12, 12)
        note = QLabel("This is how the tile looks in the list of layouts. The short description is the text on it.", tile_page)
        note.setWordWrap(True)
        note.setStyleSheet(SECONDARY_TEXT_STYLE)
        tile_column.addWidget(note)
        self._tile_slot = QVBoxLayout()
        tile_column.addLayout(self._tile_slot)
        tile_column.addStretch()
        self._tabs.addTab(tile_page, "Tile")
        column.addWidget(self._tabs, 1)
        # The Page is drawn again each time it is shown: drawn while its tab was hidden (the window just opening) it came out
        # wrongly until the person went to Tile and back.
        self._entry: CatalogEntry | None = None
        self._tabs.currentChanged.connect(lambda _index: self._redraw_page())
        self._hint = QLabel("", self)
        self._hint.setWordWrap(True)
        self._hint.setStyleSheet(SECONDARY_TEXT_STYLE)
        column.addWidget(self._hint)
        self.panel.show()

    def say(self, words: str) -> None:
        """A line under the tabs (what is wrong with the preview, or what to do to get one)."""
        self._hint.setText(words)

    def show_nothing(self, words: str) -> None:
        """No preview: the tabs are hidden and the line says why."""
        self._tabs.hide()
        self._hint.setText(words)

    def showEvent(self, event) -> None:
        super().showEvent(event)
        self._redraw_page()

    def _redraw_page(self) -> None:
        """Draws the Page tab again, once it is really on screen, so it is measured at its real size."""
        if self._entry is None or not self._tabs.isVisible() or self._tabs.currentWidget() is not self.panel:
            return
        scroll = self.panel.scroll_value()

        def draw() -> None:
            self.panel.show_entry(self._entry)
            self.panel.set_scroll_value(scroll)

        QTimer.singleShot(0, draw)

    def show_entry(self, entry: CatalogEntry) -> None:
        self._entry = entry
        self._tabs.show()
        self._hint.setText("")
        # Showing a layout scrolls the panel to its top: put it back, so typing does not make the preview jump.
        scroll = self.panel.scroll_value()
        self.panel.show_entry(entry)
        QTimer.singleShot(0, lambda: self.panel.set_scroll_value(scroll))
        while self._tile_slot.count():
            widget = self._tile_slot.takeAt(0).widget()
            if widget is not None:
                widget.hide()
                widget.setParent(None)
                widget.deleteLater()
        # The tile shows the short description and nothing else (until it is written, the line that says what goes there).
        tile_entry = dataclasses.replace(entry, description="", short_description=entry.short_description or SHORT_PLACEHOLDER)
        card = LayoutCard(tile_entry, self)
        card.setFixedWidth(300)
        card.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        card.setCursor(Qt.CursorShape.ArrowCursor)
        self._tile_slot.addWidget(card, 0, Qt.AlignmentFlag.AlignLeft)

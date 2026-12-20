"""The Text Rules page (the "Text Rules" tab in the sidebar): the Text Filters on top (their sections are Ignored
Words, Chat and Repeated Text, Fix OCR Mistakes, and Numbers and Units) and Text Replacement under them (the section
called Text Automation, with the "Use Text Replacement" box). The two parts keep their own pages; this puts them in one
scrolling page: the filters as tall as they need to be, and the rules under them with plenty of room."""
from PySide6.QtWidgets import QFrame, QScrollArea, QVBoxLayout, QWidget

from ui.text_rules.text_filters_page import TextFiltersPage
from ui.text_rules.text_replacement_page import TextReplacementPage

# The rules list needs at least this much room, so it is usable without scrolling inside it.
RULES_MIN_HEIGHT = 320


class TextRulesPage(QWidget):
    def __init__(self, filters: TextFiltersPage, replacement: TextReplacementPage, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.filters_page = filters
        self.replacement_page = replacement
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        scroll = QScrollArea(self)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        outer.addWidget(scroll)
        content = QWidget(scroll)
        scroll.setWidget(content)
        layout = QVBoxLayout(content)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)
        layout.addWidget(filters)
        replacement.setMinimumHeight(RULES_MIN_HEIGHT)
        layout.addWidget(replacement, 1)
        self.first_focus_widget = filters.first_focus_widget

    def refresh(self) -> None:
        self.filters_page.refresh()
        self.replacement_page.refresh()

"""My Layouts and the Layout Browser as pages of the main window (tabs in its sidebar). Each page has a top row with its search box and
its buttons, and under it the layouts."""
from collections.abc import Callable

from PySide6.QtCore import Signal
from PySide6.QtWidgets import QHBoxLayout, QLineEdit, QPushButton, QVBoxLayout, QWidget

from services.speech.tts_service import TtsService
from ui.layouts.layout_browser_page import LayoutBrowserPage
from ui.layouts.my_layouts_dialog import MyLayoutsPage


class LayoutTabPage(QWidget):
    """One of the two pages. kind: "mine" (My Layouts) or "browser" (the Layout Browser)."""

    layout_chosen = Signal(str)  # The path of the layout to open (My Layouts).
    my_layouts_requested = Signal()  # The person pressed Go to My Layouts in the browser's panel.
    layout_renamed = Signal(str, str)  # A layout file got another name (old path, new path).
    merge_ready = Signal(object)  # A merge was picked in either page: the program opens it, unsaved (a PendingMerge).

    def __init__(
        self, kind: str, parent: QWidget | None, current_path: Callable[[], str | None], layout_folder: Callable[[], str],
        tts_service: TtsService, hotkey_service, quick_text: Callable[[], str], last_layout: Callable[[], str],
    ) -> None:
        super().__init__(parent)
        column = QVBoxLayout(self)
        column.setContentsMargins(0, 0, 0, 0)
        column.setSpacing(0)
        top = QHBoxLayout()
        top.setContentsMargins(12, 10, 12, 4)
        top.setSpacing(8)
        self.search = QLineEdit(self)
        self.search.setClearButtonEnabled(True)
        self.search.setMinimumWidth(90)
        self.search.setMaximumWidth(300)
        self.my_layouts: MyLayoutsPage | None = None
        self.browser: LayoutBrowserPage | None = None
        if kind == "mine":
            self.search.setPlaceholderText("Search your layouts")
            self.search.setAccessibleName("Search your layouts")
            self.my_layouts = MyLayoutsPage(self, current_path, self.search, last_layout, hotkey_service)
            self.my_layouts.layout_chosen.connect(self.layout_chosen)
            self.my_layouts.layout_renamed.connect(self.layout_renamed)
            self.my_layouts.merge_ready.connect(self.merge_ready)
            top.addWidget(self.my_layouts.toolbar)
            top.addStretch(1)
            top.addWidget(self.search, 1)  # Just left of Delete.
            top.addWidget(self.my_layouts.far_controls)
            column.addLayout(top)
            column.addWidget(self.my_layouts, 1)
        else:
            self.search.setPlaceholderText("Search layouts, games, makers")
            self.search.setAccessibleName("Search layouts, games, makers")
            self.browser = LayoutBrowserPage(self, layout_folder, current_path, tts_service, hotkey_service, quick_text, self.search)
            self.browser.my_layouts_requested.connect(self.my_layouts_requested)
            self.browser.merge_ready.connect(self.merge_ready)
            top.addWidget(self.search, 1)
            top.insertWidget(0, self.browser.category_box)
            top.addWidget(self.browser.right_controls)
            top.addStretch(1)
            top.addWidget(self.browser.far_controls)
            column.addLayout(top)
            column.addWidget(self.browser, 1)
        self.first_focus_widget = self.search
        if self.my_layouts is not None:  # Tab goes the way the row reads: the buttons, the search, Delete.
            buttons = self.my_layouts.toolbar.findChildren(QPushButton)
            self.first_focus_widget = buttons[0]
            row = [*buttons, self.search, *self.my_layouts.far_controls.findChildren(QPushButton)]
            for before, after in zip(row, row[1:]):
                QWidget.setTabOrder(before, after)

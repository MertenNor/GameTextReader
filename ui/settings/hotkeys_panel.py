"""All Hotkeys: a panel that slides in over a page and lists every hotkey of the app in one place (the ones in
Settings, each area's, each combo's, Repeat Latest Scan and the one that picks a detection area), each as the same
hotkey button as everywhere else. One tab has the hotkeys that are the same in every layout, the other the ones saved
with the current layout. Pressing one starts the same "press your new hotkey" flow as the hotkey's own
button, so what happens to the hotkey is the same wherever it is set. This panel only shows and asks."""
from collections.abc import Callable
from dataclasses import dataclass

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QAbstractItemView,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QPushButton,
    QTabBar,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from ui.constants import SECONDARY_TEXT_STYLE, TABLE_HEADER_STYLE
from ui.hotkeys.hotkey_button import DEFAULT_HOTKEY_LABEL, HotkeyButton, format_hotkey
from ui.hotkeys.hotkey_capture import HotkeyCapture
from ui.widgets.slide_panel import SlidePanel

NAME, WHERE, KEYS = range(3)
GLOBAL_TAB, LAYOUT_TAB = range(2)
MIN_WIDTH = 560


@dataclass
class HotkeyEntry:
    group: str  # Where it is set: "Settings", "Read Areas", "Combos"...
    name: Callable[[], str]
    get: Callable[[], str | None]  # The hotkey now, or None.
    capture: HotkeyCapture  # The flow that sets it.
    set: Callable[[str | None], None]  # Puts a hotkey back (None: none), for Undo and Redo.
    description: Callable[[], str]  # What the hotkey does, for the hint on it.
    in_layout: bool = False  # Saved with the layout, not the same in every layout.


class HotkeysPanel(SlidePanel):
    def __init__(self, entries: Callable[[], list[HotkeyEntry]], parent: QWidget) -> None:
        """entries: gives every hotkey there is now (asked each time the panel opens)."""
        super().__init__(parent, "hotkeysPanel")
        self._entries_source = entries
        self._entries: list[HotkeyEntry] = []
        self._connected: set[int] = set()
        self._buttons: list[HotkeyButton] = []
        # The hotkeys as they were (one for each entry), and the states Undo and Redo go back and forward to.
        self._state: list[str | None] = []
        self._undo_stack: list[list[str | None]] = []
        self._redo_stack: list[list[str | None]] = []
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(10)

        header = QHBoxLayout()
        title = QLabel("All Hotkeys", self)
        title.setStyleSheet("font-size: 14px; font-weight: bold;")
        header.addWidget(title)
        header.addStretch()
        self._undo_button = QPushButton("Undo", self)
        self._undo_button.setAccessibleDescription("Take back the last hotkey change")
        self._undo_button.clicked.connect(self._on_undo)
        header.addWidget(self._undo_button)
        self._redo_button = QPushButton("Redo", self)
        self._redo_button.setAccessibleDescription("Do the hotkey change again that was taken back")
        self._redo_button.clicked.connect(self._on_redo)
        header.addWidget(self._redo_button)
        self._close_button = QPushButton("Close", self)
        self._close_button.setAccessibleDescription("Close All Hotkeys")
        self._close_button.clicked.connect(self.slide_out)
        header.addWidget(self._close_button)
        layout.addLayout(header)

        note = QLabel("Press a hotkey to change it. One that is already used asks first.", self)
        note.setWordWrap(True)
        note.setStyleSheet(SECONDARY_TEXT_STYLE)
        layout.addWidget(note)

        self._search = QLineEdit(self)
        self._search.setPlaceholderText("Search hotkeys")
        self._search.setAccessibleName("Search hotkeys")
        self._search.setAccessibleDescription("Show only the hotkeys on this tab with these words in their name, place or key")
        self._search.setClearButtonEnabled(True)
        self._search.textChanged.connect(self._apply_filter)
        layout.addWidget(self._search)

        self._tabs = QTabBar(self)
        self._tabs.setAccessibleName("Which hotkeys")
        self._tabs.setExpanding(False)
        self._tabs.setDrawBase(False)
        self._tabs.addTab("Global Hotkeys")
        self._tabs.addTab("Current Layout")
        self._tabs.setTabToolTip(GLOBAL_TAB, "The same in every layout")
        self._tabs.setTabToolTip(LAYOUT_TAB, "Saved with the layout that is open")
        self._tabs.currentChanged.connect(self._apply_filter)
        layout.addWidget(self._tabs)

        self._table = QTableWidget(0, 3, self)
        self._table.setTabKeyNavigation(False)  # Tab leaves the table (the arrow keys move inside it); it does not walk every cell.
        self._table.setAccessibleName("Hotkeys")
        self._table.setHorizontalHeaderLabels(["Name", "Where", "Hotkey"])
        self._table.verticalHeader().hide()
        self._table.setShowGrid(False)
        self._table.setWordWrap(False)
        self._table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self._table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        header_view = self._table.horizontalHeader()
        header_view.setStyleSheet(TABLE_HEADER_STYLE)
        header_view.setSectionResizeMode(NAME, QHeaderView.ResizeMode.Stretch)
        header_view.setSectionResizeMode(WHERE, QHeaderView.ResizeMode.ResizeToContents)
        header_view.setSectionResizeMode(KEYS, QHeaderView.ResizeMode.Fixed)
        # Right-click anywhere on a hotkey's row gives the same menu as on its button.
        self._table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self._table.customContextMenuRequested.connect(self._on_row_menu)
        layout.addWidget(self._table, 1)
        self._empty = QLabel("No hotkeys match.", self)
        self._empty.setStyleSheet(SECONDARY_TEXT_STYLE)
        self._empty.hide()
        layout.addWidget(self._empty)
        self.focus_widget = self._close_button

    def panel_width(self, page_width: int) -> int:
        return min(page_width, max(MIN_WIDTH, page_width // 2))

    def slide_in(self) -> None:
        self._entries = self._entries_source()
        for entry in self._entries:
            if id(entry.capture) not in self._connected:
                self._connected.add(id(entry.capture))
                entry.capture.finished.connect(self._on_changed)
        self._undo_stack.clear()
        self._redo_stack.clear()
        self._state = [entry.get() for entry in self._entries]
        self._fill()
        self._update_undo_buttons()
        super().slide_in()

    def _fill(self) -> None:
        self._search.blockSignals(True)
        self._search.clear()
        self._search.blockSignals(False)
        self._table.setRowCount(len(self._entries))
        self._buttons = []
        for row, entry in enumerate(self._entries):
            for column, text in ((NAME, entry.name()), (WHERE, entry.group)):
                self._table.setItem(row, column, QTableWidgetItem(text))
            self._table.setItem(row, KEYS, QTableWidgetItem())
            # The hotkey as the same button as everywhere else: pressing it sets a new one.
            button = HotkeyButton(DEFAULT_HOTKEY_LABEL, self._table)
            button.setAccessibleName(f"Hotkey for {entry.name()}")
            button.setAccessibleDescription("Press to set a new hotkey")
            hint = self._hint(entry)
            for widget in (button,):
                widget.setToolTip(hint)
            for column in (NAME, WHERE, KEYS):
                self._table.item(row, column).setToolTip(hint)
            button.clicked.connect(lambda _checked=False, entry=entry: self._change(entry))
            # Right-click gives the same menu as on the hotkey's own button.
            button.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
            button.customContextMenuRequested.connect(
                lambda position, entry=entry, button=button: entry.capture.show_menu(button.mapToGlobal(position), self.window())
            )
            self._table.setCellWidget(row, KEYS, button)
            self._buttons.append(button)
        self.refresh()
        self._apply_filter()

    @staticmethod
    def _hint(entry: HotkeyEntry) -> str:
        """The hint over a hotkey: its name, and what it does."""
        what = entry.description().strip()
        if what.lower().startswith("set a hotkey that "):
            what = what[len("set a hotkey that "):]
        what = (what[:1].upper() + what[1:]).rstrip(".")
        return f"{entry.name()}: {what}." if what else entry.name()

    def refresh(self) -> None:
        """Shows each hotkey as it is now (one was just set)."""
        widest = 0
        for row, (entry, button) in enumerate(zip(self._entries, self._buttons)):
            hotkey = entry.get()
            button.set_hotkey(hotkey, DEFAULT_HOTKEY_LABEL)
            widest = max(widest, button.sizeHint().width())
            item = self._table.item(row, KEYS)
            if item is not None:
                # What a search looks through, and what a screen reader reads for the row.
                item.setData(Qt.ItemDataRole.UserRole, format_hotkey(hotkey) if hotkey else "none")
                item.setData(Qt.ItemDataRole.AccessibleTextRole, f"{entry.name()}, {entry.group}, {item.data(Qt.ItemDataRole.UserRole)}")
            self._table.setRowHeight(row, max(button.sizeHint().height() + 8, 32))
        self._table.setColumnWidth(KEYS, max(widest + 16, 120))

    def _on_changed(self) -> None:
        """A hotkey was set, changed or taken away: it is a step Undo can go back from."""
        now = [entry.get() for entry in self._entries]
        if now != self._state:
            self._undo_stack.append(self._state)
            self._redo_stack.clear()
            self._state = now
        self.refresh()
        self._update_undo_buttons()

    def _go_to(self, wanted: list[str | None]) -> None:
        """Puts every hotkey back as in a state. The ones that differ are all let go first, so a key that moves from
        one to another is free when the other asks for it."""
        differing = [(entry, hotkey) for entry, hotkey in zip(self._entries, wanted) if entry.get() != hotkey]
        for entry, _hotkey in differing:
            entry.set(None)
        for entry, hotkey in differing:
            if hotkey is not None:
                entry.set(hotkey)
        self._state = [entry.get() for entry in self._entries]
        self.refresh()

    def _on_undo(self) -> None:
        if not self._undo_stack:
            return
        self._redo_stack.append(self._state)
        self._go_to(self._undo_stack.pop())
        self._update_undo_buttons()

    def _on_redo(self) -> None:
        if not self._redo_stack:
            return
        self._undo_stack.append(self._state)
        self._go_to(self._redo_stack.pop())
        self._update_undo_buttons()

    def _update_undo_buttons(self) -> None:
        """Greys out what can't be done. A button that is about to be disabled gives up the focus first: a focused
        control that is switched off hands focus to the sidebar, which switches page."""
        for button, available in ((self._undo_button, bool(self._undo_stack)), (self._redo_button, bool(self._redo_stack))):
            if not available and button.hasFocus():
                other = self._redo_button if button is self._undo_button else self._undo_button
                (other if other.isEnabled() else self._close_button).setFocus()
            button.setEnabled(available)

    def _on_row_menu(self, position) -> None:
        row = self._table.rowAt(position.y())
        if 0 <= row < len(self._entries):
            self._entries[row].capture.show_menu(self._table.viewport().mapToGlobal(position), self.window())

    def _change(self, entry: HotkeyEntry) -> None:
        # The dialog opens on top of this window, which the panel is part of.
        entry.capture.start(self.window())

    def _apply_filter(self) -> None:
        """Shows the rows of the chosen tab that match the search."""
        words = self._search.text().lower().split()
        in_layout = self._tabs.currentIndex() == LAYOUT_TAB
        shown = 0
        for row, entry in enumerate(self._entries):
            keys = self._table.item(row, KEYS).data(Qt.ItemDataRole.UserRole) or ""
            text = " ".join([self._table.item(row, NAME).text().lower(), self._table.item(row, WHERE).text().lower(), keys.lower()])
            visible = entry.in_layout == in_layout and all(word in text for word in words)
            self._table.setRowHidden(row, not visible)
            shown += visible
        self._empty.setVisible(bool(words) and shown == 0)

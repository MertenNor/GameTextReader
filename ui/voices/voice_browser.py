"""The left side of the Voice Manager: a tab for each voice engine (and one for all of them) and the voices as a
list. A voice that is in My
Voices is greyed. A voice's name has its language under it. The columns can be dragged wider or narrower, and a long text is cut short (the pop-up
over it shows all). The browser only shows and asks: the page that owns it keeps the voices
(services/speech/voice_library_service.py)."""
from dataclasses import dataclass

from PySide6.QtCore import QPoint, Qt, QTimer, Signal
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent, QBrush, QColor, QIcon, QPainter, QPixmap
from PySide6.QtWidgets import (
    QAbstractItemView,
    QFrame,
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

from ui.constants import SECONDARY_TEXT_STYLE, TABLE_HEADER_STYLE, ERROR_TEXT_STYLE
from ui.voices.voice_columns import KOKORO, PIPER, is_online_group

NUMBER, NAME, TYPE, ENGINE, PLAY = range(5)
# The colour of a voice that is already in My Voices.
IN_MINE_COLOR = QColor("#8a8f96")
# The most characters a field shows; more is cut short with "...". The pop-up over it has all of it.
MAX_NAME, MAX_LANGUAGE, MAX_TYPE = 22, 16, 20
# The tab that lists every voice of every engine.
ALL_GROUP = "all"
TAB_STYLE = (
    "QTabBar::tab { font-size: 14px; font-weight: bold; padding: 6px 14px; color: #8a8f96;"
    " background-color: #eceff3; border: 1px solid #c9d1da; border-bottom: 1px solid #000000; }"
    "QTabBar::tab:selected { color: #000000; background-color: #ffffff; border: 1px solid #000000;"
    " border-bottom: 4px solid #000000; }"
    "QTabBar::tab:hover:!selected { color: #333333; background-color: #dde3ea; }"
)


@dataclass
class VoiceEntry:
    voice: str  # The voice's name, as the rest of the program knows it.
    number: int
    name: str
    details: list[str]  # Language, type ...
    in_mine: bool
    engine: str = ""  # Which engine it is from (shown in the All Voices tab).
    # A custom voice whose original voice is gone: shown greyed, with no Listen, until the original is back.
    missing: bool = False


def _red_dot() -> QIcon:
    """A small red dot, shown in front of a tab's name."""
    pixmap = QPixmap(14, 14)
    pixmap.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pixmap)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    painter.setBrush(QColor("#d03a3a"))
    painter.setPen(QColor("#a12323"))
    painter.drawEllipse(2, 2, 10, 10)
    painter.end()
    return QIcon(pixmap)


def _short(text: str, limit: int) -> str:
    return text if len(text) <= limit else text[: limit - 3].rstrip() + "..."


class VoiceBrowser(QWidget):
    # A right-click on a voice (its name, where).
    menu_requested = Signal(str, QPoint)
    # The listen button of a voice (its name) was pressed.
    play_requested = Signal(str)
    # A voice was picked (or None: nothing is).
    picked_changed = Signal(object)
    # The button of an empty tab: the tab's id (an engine's, or "all").
    add_voices_requested = Signal(str)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._groups: list[str] = []
        self._entries: dict[str, list[VoiceEntry]] = {}
        self._messages: dict[str, str] = {}
        self._picked: str | None = None
        self._sized_for: str | None = None

        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(8)

        self._tabs = QTabBar(self)
        self._tabs.setAccessibleName("Voice engines")
        self._tabs.setStyleSheet(TAB_STYLE)
        self._tabs.setDrawBase(False)
        self._tabs.setExpanding(False)
        self._tabs.currentChanged.connect(self._on_tab_changed)
        layout.addWidget(self._tabs)
        # Under the tabs: narrows the voices of the tab that is open to those with these words in them.
        self._search = QLineEdit(self)
        self._search.setPlaceholderText("Search voices")
        self._search.setAccessibleName("Search voices")
        self._search.setAccessibleDescription("Show only the voices of this tab with these words in their name, language or type")
        self._search.setClearButtonEnabled(True)
        self._search.textChanged.connect(self._show_current)
        layout.addWidget(self._search)
        # Said to screen readers a moment after the typing stops, not at every key.
        self._search_count = 0
        self._search_announce = QTimer(self)
        self._search_announce.setSingleShot(True)
        self._search_announce.setInterval(600)
        self._search_announce.timeout.connect(self._announce_search)

        self._table = QTableWidget(0, 5, self)
        self._table.setTabKeyNavigation(False)  # Tab leaves the table (the arrow keys move inside it); it does not walk every cell.
        self._table.setAccessibleName("Voices")
        self._table.setHorizontalHeaderLabels(["#", "Name & Language", "Type", "Engine", "Listen"])
        self._table.verticalHeader().hide()
        self._table.setShowGrid(False)
        self._table.setWordWrap(False)
        self._table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self._table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        # Every column can be dragged wider or narrower by its header edge; the last text column takes what is left.
        header = self._table.horizontalHeader()
        header.setStyleSheet(TABLE_HEADER_STYLE)
        header.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        header.setSectionResizeMode(PLAY, QHeaderView.ResizeMode.Fixed)
        for column in (TYPE, ENGINE, PLAY):
            self._table.horizontalHeaderItem(column).setTextAlignment(Qt.AlignmentFlag.AlignCenter)
        header.setStretchLastSection(False)
        self._table.itemSelectionChanged.connect(self._on_table_selected)
        self._table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self._table.customContextMenuRequested.connect(self._on_table_menu)
        # The list and the words about it (no voices yet, or what is wrong) are in one box, so the words are
        # inside the field where the voices usually sit.
        field = QFrame(self)
        field.setObjectName("voiceField")
        field.setStyleSheet("QFrame#voiceField { background-color: palette(base); border: 1px solid #8a8f96; }")
        field_layout = QVBoxLayout(field)
        field_layout.setContentsMargins(1, 1, 1, 1)
        field_layout.setSpacing(0)
        self._table.setFrameShape(QFrame.Shape.NoFrame)
        field_layout.addWidget(self._table, 1)
        layout.addWidget(field, 1)

        self._message = QLabel(self)
        self._message.setWordWrap(True)
        self._message.setStyleSheet(SECONDARY_TEXT_STYLE + " padding: 8px; background: transparent; border: none;")
        field_layout.addWidget(self._message)
        # Under the words of an empty tab: opens the window where voices are downloaded or added, on that engine.
        self._add_voices_button = QPushButton("Download or Add Voices...", self)
        self._add_voices_button.setAccessibleDescription("Open Download or Add Voices on this engine")
        self._add_voices_button.clicked.connect(lambda: self.add_voices_requested.emit(self.current_group() or ""))
        self._add_voices_button.hide()
        field_layout.addWidget(self._add_voices_button, 0, Qt.AlignmentFlag.AlignLeft)
        # What is wrong with the voices of a tab (shown in the field while that tab is open, with a red dot on
        # the tab itself).
        self._warnings: dict[str, str] = {}
        self._warning_label = QLabel(self)
        self._warning_label.setWordWrap(True)
        self._warning_label.setStyleSheet(ERROR_TEXT_STYLE + " padding: 8px; background: transparent; border: none;")
        self._warning_label.setAccessibleName("Warning")
        self._warning_label.hide()
        field_layout.addWidget(self._warning_label)
        field_layout.addStretch(0)  # Takes the room instead of the list while there are no voices to list.
        self._field_layout = field_layout
        self._titles: dict[str, str] = {}

    # -- what is shown -------------------------------------------------------------------------

    def set_groups(self, groups: list[str], titles: dict[str, str]) -> None:
        """The engine tabs, in order."""
        current = self.current_group()
        self._titles = dict(titles)
        self._tabs.blockSignals(True)
        while self._tabs.count():
            self._tabs.removeTab(0)
        for group in groups:
            self._tabs.addTab(titles[group])
        self._groups = list(groups)
        self._tabs.setCurrentIndex(self._groups.index(current) if current in self._groups else 0)
        self._tabs.blockSignals(False)
        self._show_warnings()

    def set_warnings(self, warnings: dict[str, str]) -> None:
        """group -> what is wrong there. A tab with a warning gets a red dot."""
        self._warnings = dict(warnings)
        self._show_warnings()

    def _show_warnings(self) -> None:
        for index, group in enumerate(self._groups):
            warning = self._warnings.get(group, "")
            self._tabs.setTabIcon(index, _red_dot() if warning else QIcon())
            self._tabs.setTabToolTip(index, "Some voices here need attention" if warning else "")
            title = self._titles.get(group, "")
            self._tabs.setAccessibleTabName(index, f"{title}, needs attention" if warning else title)
        self._show_current_warning()

    def _show_current_warning(self) -> None:
        text = self._warnings.get(self.current_group() or "", "")
        self._warning_label.setText(text)
        self._warning_label.setVisible(bool(text))

    def set_voices(self, entries: dict[str, list[VoiceEntry]], messages: dict[str, str]) -> None:
        self._entries, self._messages = entries, messages
        self._show_current()

    def current_group(self) -> str | None:
        index = self._tabs.currentIndex()
        return self._groups[index] if 0 <= index < len(self._groups) else None

    def picked(self) -> str | None:
        return self._picked

    def pick(self, voice: str | None) -> None:
        """Picks a voice, or (None) none."""
        self._picked = voice
        self._table.blockSignals(True)
        if voice is None:
            self._table.clearSelection()
        else:
            for row in range(self._table.rowCount()):
                if self._table.item(row, NAME).data(Qt.ItemDataRole.UserRole) == voice:
                    self._table.selectRow(row)
        self._table.blockSignals(False)
        self.picked_changed.emit(voice)

    def is_missing(self, voice: str) -> bool:
        """Whether this voice is one shown greyed because its original voice is gone."""
        return any(entry.voice == voice and entry.missing for entries in self._entries.values() for entry in entries)

    def first_focus_widget(self) -> QWidget:
        return self._tabs

    def focus_list(self) -> None:
        self._table.setFocus()

    # -- building the list ---------------------------------------------------------------------

    def _show_current(self) -> None:
        group = self.current_group()
        everything = self._entries.get(group or "", [])
        words = self._search.text().lower().split()
        entries = [entry for entry in everything if all(word in self._searchable(entry) for word in words)] if words else everything
        if self._picked and all(entry.voice != self._picked for entry in everything):
            self._picked = None
        self._build_table(entries, True, everything)  # The Engine column shows on every tab.
        if not everything:
            message = self._messages.get(group or "", "")
        else:
            message = "" if entries else "No voices match your search."
        self._message.setText(message)
        self._message.setVisible(bool(message))
        # Only in a tab that has nothing yet, and whose voices come from Download or Add Voices.
        self._add_voices_button.setVisible(bool(everything) is False and (group in (ALL_GROUP, PIPER, KOKORO) or is_online_group(group or "")))
        self._search_count = len(entries)
        if words:
            self._search_announce.start()
        # With no voices the list has nothing to show, so the words sit at the top of the field.
        self._table.setVisible(bool(entries))
        self._field_layout.setStretch(0, 1 if entries else 0)
        self._field_layout.setStretch(self._field_layout.count() - 1, 0 if entries else 1)
        self._show_current_warning()

    @staticmethod
    def _searchable(entry: VoiceEntry) -> str:
        return " ".join([entry.name, *entry.details, entry.engine]).lower()

    def _announce_search(self) -> None:
        if self._search.text().strip():
            text = f"{self._search_count} voice{'' if self._search_count == 1 else 's'} found"
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, text))

    def _build_table(self, entries: list[VoiceEntry], show_engine: bool, for_sizing: list[VoiceEntry] | None = None) -> None:
        self._table.blockSignals(True)
        self._table.setRowCount(len(entries))
        for row, entry in enumerate(entries):
            language = entry.details[0] if entry.details else ""
            kind = entry.details[1] if len(entry.details) > 1 else ""
            hover = ", ".join([entry.name, *entry.details, *([entry.engine] if entry.engine else [])])
            name = QTableWidgetItem(_short(entry.name, MAX_NAME) + (f"\n{_short(language, MAX_LANGUAGE)}" if language else ""))
            name.setData(Qt.ItemDataRole.UserRole, entry.voice)
            name.setData(
                Qt.ItemDataRole.AccessibleTextRole,
                f"{entry.name}, {', '.join(entry.details)}, "
                f"{'in My Voices' if entry.in_mine else 'not in My Voices'}",
            )
            cells = {
                NUMBER: "-" if entry.missing else f"{entry.number}.",
                NAME: name,
                TYPE: _short(kind, MAX_TYPE),
                ENGINE: entry.engine,
            }
            for column, content in cells.items():
                item = content if isinstance(content, QTableWidgetItem) else QTableWidgetItem(content)
                item.setToolTip(hover)
                if entry.in_mine:
                    item.setForeground(QBrush(IN_MINE_COLOR))
                elif entry.missing:
                    item.setForeground(QBrush(QColor("#8a8a8a")))
                # The name and language sit at the left, in the middle of the row; Type and Engine are centred.
                item.setTextAlignment(
                    Qt.AlignmentFlag.AlignCenter
                    if column in (TYPE, ENGINE)
                    else Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter
                )
                self._table.setItem(row, column, item)
            play = QPushButton("▶", self._table)
            play.setToolTip("Listen")
            play.setAccessibleName(f"Listen to {entry.name}")
            play.clicked.connect(lambda _checked=False, voice=entry.voice: self.play_requested.emit(voice))
            play.setEnabled(not entry.missing)
            self._table.setCellWidget(row, PLAY, play)
            self._table.setRowHeight(row, self._table.fontMetrics().lineSpacing() * 2 + 10)
            if entry.voice == self._picked:
                self._table.selectRow(row)
        self._table.setColumnHidden(ENGINE, not show_engine)
        # The last text column takes the room that is left.
        header = self._table.horizontalHeader()
        header.setSectionResizeMode(TYPE, QHeaderView.ResizeMode.Interactive if show_engine else QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(ENGINE, QHeaderView.ResizeMode.Stretch if show_engine else QHeaderView.ResizeMode.Interactive)
        # Sized for every voice of the tab, so the columns don't change width as the search narrows the list.
        self._size_columns(for_sizing if for_sizing is not None else entries, show_engine)
        self._table.blockSignals(False)

    def _size_columns(self, entries: list[VoiceEntry], show_engine: bool) -> None:
        """Gives each column the room its text needs (the first time a tab is shown); after that the user's widths
        stay."""
        group = self.current_group()
        if self._sized_for == group and self._table.columnWidth(NAME) > 0:
            return
        self._sized_for = group
        metrics = self._table.fontMetrics()
        padding = 20

        def widest(texts: list[str], title: str) -> int:
            return max([metrics.horizontalAdvance(title), *(metrics.horizontalAdvance(text) for text in texts)]) + padding

        kinds = [_short(e.details[1], MAX_TYPE) for e in entries if len(e.details) > 1]
        self._table.setColumnWidth(NUMBER, widest([f"{e.number}." for e in entries], "#") - 8)
        lines = [_short(e.name, MAX_NAME) for e in entries] + [_short(e.details[0], MAX_LANGUAGE) for e in entries if e.details]
        self._table.setColumnWidth(NAME, widest(lines, "Name & Language") + 12)
        self._table.setColumnWidth(TYPE, widest(kinds, "Type"))
        self._table.setColumnWidth(ENGINE, widest([e.engine for e in entries], "Engine"))
        # Just wide enough for its title: a button is 75 pixels or more by itself, far more than the small ▶ needs.
        self._table.setColumnWidth(PLAY, metrics.horizontalAdvance("Listen") + 14)

    # -- events --------------------------------------------------------------------------------

    def _on_tab_changed(self, _index: int) -> None:
        self._picked = None
        self._show_current()
        self.picked_changed.emit(None)

    def _on_table_selected(self) -> None:
        rows = self._table.selectionModel().selectedRows()
        voice = self._table.item(rows[0].row(), NAME).data(Qt.ItemDataRole.UserRole) if rows else None
        self._picked = voice
        self.picked_changed.emit(voice)

    def _on_table_menu(self, position: QPoint) -> None:
        item = self._table.itemAt(position)
        if item is None:
            return
        voice = self._table.item(item.row(), NAME).data(Qt.ItemDataRole.UserRole)
        self._table.selectRow(item.row())
        self.menu_requested.emit(voice, self._table.viewport().mapToGlobal(position))

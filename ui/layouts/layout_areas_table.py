"""A table of a layout's areas: name, kind and hotkey (drawn as key caps, like the hotkey buttons). It only shows what it is
given: the Layout Browser's panel and the Submit a Layout window both use it."""
import re

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QAbstractItemView,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from ui.constants import TABLE_HEADER_STYLE
from ui.widgets.elided_label import ElidedLabel
from ui.hotkeys.hotkey_button import HotkeyCaps, format_hotkey
from ui.widgets.play_icon import play_icon

ROW_HEIGHT = 30
VOICE_ROW_HEIGHT = 44  # A row that has the voice under the name.


class AreasTable(QTableWidget):
    # An area's tick was changed (only for a table with ticks).
    ticks_changed = Signal()
    # The tiny Listen button of an area was pressed: the voice (its name) to hear.
    listen_requested = Signal(str)

    def __init__(self, accessible_name: str, parent: QWidget | None = None, ticks: bool = False) -> None:
        """ticks: a tick before each area's name, all ticked, for choosing which areas are kept."""
        super().__init__(0, 3, parent)
        self._ticks = ticks
        if ticks:
            self.itemChanged.connect(lambda _item: self.ticks_changed.emit())
        self.setAccessibleName(accessible_name)
        self.setHorizontalHeaderLabels(["Name", "Kind", "Hotkey"])
        self.verticalHeader().hide()
        self.setShowGrid(False)
        self.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        header = self.horizontalHeader()
        header.setStyleSheet(TABLE_HEADER_STYLE)
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)

    def set_areas(
        self, rows: list[tuple[str, str, str | None]], voices: list[tuple[str | None, bool | None, str]] | None = None, listen: bool = False,
        boxes: list[str] | None = None,
    ) -> None:
        """boxes: where each area's box is, in words, for a column before the hotkey (only without the Listen column and ticks).
        rows: (name, kind, the raw hotkey or None) each. The table is as tall as its rows. voices: for each row (the voice's name or None,
        whether it can be used here or None when that is not known, why not in a few words): the voice is written under the name. listen: a
        column after the name with a tiny Listen button for each voice (grey, with the reason as its hint, when the voice is missing)."""
        self.blockSignals(True)
        with_listen = voices is not None and listen
        self.setColumnCount(4 if with_listen else 3)
        # With the Listen column: Name, Listen, Kind, Hotkey. Without: Name, Kind, Hotkey.
        kind_column, hotkey_column = (2, 3) if with_listen else (1, 2)
        if with_listen:
            self.setHorizontalHeaderLabels(["Name", "Listen", "Kind", "Hotkey"])
            for column in (1, 2, 3):
                self.horizontalHeader().setSectionResizeMode(column, QHeaderView.ResizeMode.ResizeToContents)
        else:
            self.setHorizontalHeaderLabels(["Name", "Kind", "Hotkey"])
        if boxes is not None:
            hotkey_column = 3
            self.setColumnCount(4)
            self.setHorizontalHeaderLabels(["Name", "Kind", "Box", "Hotkey"])
            for column in (1, 2, 3):
                self.horizontalHeader().setSectionResizeMode(column, QHeaderView.ResizeMode.ResizeToContents)
        self.setRowCount(len(rows))
        for row, (name, kind, hotkey) in enumerate(rows):
            voice, here, why = voices[row] if voices is not None else (None, None, "")
            for column, text in ((0, name), (kind_column, kind)):
                self.setItem(row, column, QTableWidgetItem(text))
            if boxes is not None:
                where = QTableWidgetItem(boxes[row])
                where.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.setItem(row, 2, where)
            if voices is not None and not self._ticks:
                self._show_voice(row, name, kind, hotkey, voice, here)
                if with_listen:
                    self._show_listen(row, name, voice, here, why)
            if self._ticks:
                first = self.item(row, 0)
                first.setFlags(first.flags() | Qt.ItemFlag.ItemIsUserCheckable)
                first.setCheckState(Qt.CheckState.Checked)
            keys = QTableWidgetItem()
            # What a screen reader reads for the row: the caps are a picture.
            keys.setData(Qt.ItemDataRole.AccessibleTextRole, f"{name}, {kind}, {format_hotkey(hotkey) if hotkey else 'no hotkey'}")
            self.setItem(row, hotkey_column, keys)
            if hotkey:
                self.setCellWidget(row, hotkey_column, HotkeyCaps(hotkey, self))
            else:
                # An area with no hotkey says so in the same box as everywhere else, not in plain words.
                unset = QLabel("Hotkey not set", self)
                unset.setStyleSheet(UNSET_HOTKEY_STYLE)
                unset.setAlignment(Qt.AlignmentFlag.AlignCenter)
                holder = QWidget(self)
                cell = QHBoxLayout(holder)
                cell.setContentsMargins(4, 0, 4, 0)
                cell.addWidget(unset, 0, Qt.AlignmentFlag.AlignCenter)
                self.setCellWidget(row, hotkey_column, holder)
            self.setRowHeight(row, VOICE_ROW_HEIGHT if voices is not None and not self._ticks else ROW_HEIGHT)
        row_height = VOICE_ROW_HEIGHT if voices is not None and not self._ticks else ROW_HEIGHT
        self.setFixedHeight(self.horizontalHeader().height() + row_height * max(len(rows), 1) + 4)
        self.blockSignals(False)

    def _show_voice(self, row: int, name: str, kind: str, hotkey: str | None, voice: str | None, here: bool | None) -> None:
        """The name with the voice under it, in grey (in amber when the voice is not on this computer)."""
        box = QWidget(self)
        column = QVBoxLayout(box)
        column.setContentsMargins(4, 2, 4, 2)
        column.setSpacing(0)
        # Cut with "..." (the whole text is the hint) when there is no room, so a long name never makes the panel wider.
        title = ElidedLabel(box)
        title.setStyleSheet("background: transparent;")
        title.set_full_text(name)
        column.addWidget(title)
        said = voice if voice else "Voice not set"
        line = ElidedLabel(box)
        line.setStyleSheet(f"background: transparent; font-size: 11px; color: {'#8a5200' if voice and here is False else '#5d6671'};")
        line.set_full_text(said + (" (missing)" if voice and here is False else ""))
        column.addWidget(line)
        # The words are in the first cell too (empty to look at), for a screen reader.
        self.item(row, 0).setText("")
        self.item(row, 0).setData(Qt.ItemDataRole.AccessibleTextRole, f"{name}, voice: {said}")
        self.setCellWidget(row, 0, box)

    def _show_listen(self, row: int, name: str, voice: str | None, here: bool | None, why: str) -> None:
        """A tiny Listen button: grey when the area has no voice or the voice is missing (the reason is its hint)."""
        button = QPushButton(self)
        button.setIcon(play_icon())
        button.setFixedSize(26, 20)
        usable = bool(voice) and here is not False
        button.setEnabled(usable)
        button.setAccessibleName(f"Listen to the voice of {name}")
        button.setToolTip("Listen" if usable else (why if voice else "This area has no voice set"))
        button.setAccessibleDescription(button.toolTip())
        if voice:
            button.clicked.connect(lambda _checked=False, voice=voice: self.listen_requested.emit(voice))
        holder = QWidget(self)
        cell = QHBoxLayout(holder)
        cell.setContentsMargins(4, 0, 4, 0)
        cell.addWidget(button, 0, Qt.AlignmentFlag.AlignCenter)
        self.setCellWidget(row, 1, holder)

    def untick(self, names: set[str]) -> None:
        """Takes the tick away from the areas with these names."""
        for row in range(self.rowCount()):
            if self._ticks and self.item(row, 0).text() in names:
                self.item(row, 0).setCheckState(Qt.CheckState.Unchecked)

    def unticked(self) -> set[str]:
        """The names of the areas whose tick was taken away."""
        return {
            self.item(row, 0).text() for row in range(self.rowCount())
            if self._ticks and self.item(row, 0).checkState() != Qt.CheckState.Checked
        }


UNSET_HOTKEY_STYLE = "background-color: #eef0f2; border: 1px solid #9aa1a9; color: #555555; padding: 2px 8px;"


def hotkey_line(text: str, parent: QWidget, show_unset: bool = False) -> QWidget:
    """A line of words that may end with "(hotkey numpad 9)": the words, then the hotkey as key caps. show_unset: a line with no
    hotkey gets a box saying "Hotkey not set", so it is clear that nothing is bound to it (and not that it was left out)."""
    found = re.search(r"\s*\(hotkey (.+)\)$", text)
    box = QWidget(parent)
    row = QHBoxLayout(box)
    row.setContentsMargins(0, 0, 0, 0)
    row.setSpacing(6)
    label = QLabel(f"• {text[:found.start()] if found else text}", box)
    row.addWidget(label)
    if found:
        row.addWidget(HotkeyCaps(found.group(1), box))
    elif show_unset:
        unset = QLabel("Hotkey not set", box)
        unset.setStyleSheet(UNSET_HOTKEY_STYLE)
        row.addWidget(unset)
    row.addStretch()
    return box

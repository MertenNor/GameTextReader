"""The Scan History page: the most recent scans (newest first), with the
selected one's text editable and replayable, plus a hotkey that replays the
latest scan from anywhere."""
import logging
import os
import zlib
from datetime import datetime

from PySide6.QtCore import QEvent, Qt, Signal
from PySide6.QtGui import QColor, QKeySequence, QPalette, QShortcut, QTextCharFormat, QTextCursor
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QFileDialog,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from constants import APP_DOCUMENTS_DIR
from services.hotkeys.hotkey_service import HotkeyService, without
from services.automation.read_service import speak_text
from services.automation.scan_history_service import ScanEntry, ScanHistory, format_entries
from services.speech.tts_service import TtsService
from ui.constants import DANGER_BUTTON_STYLE, REPLACED_HIGHLIGHT, SECONDARY_TEXT_STYLE, TABLE_HEADER_STYLE, WARNING_TEXT_STYLE
from ui.hotkeys.hotkey_button import DEFAULT_HOTKEY_LABEL, HotkeyButton
from ui.hotkeys.hotkey_capture import HotkeyCapture
from ui.read_areas.save_history_dialog import SaveHistoryDialog
from ui.voices.voice_columns import VoiceComboBox

NO_TEXT_LABEL = "No text was detected"
EMPTY_HISTORY_TEXT = "No scans yet. Press an area's hotkey to read it."
NO_MATCH_TEXT = "No scan has these words in it."
# The selected row while the list isn't in use: still visible, but dimmed.
DIMMED_HIGHLIGHT = QColor("#d4d4d4")
DIMMED_HIGHLIGHT_TEXT = QColor("#000000")
REPEAT_HOTKEY_NAME = "Repeat Latest Scan"

_COLUMN_TIME, _COLUMN_AREA, _COLUMN_TEXT, _COLUMN_DELETE = range(4)
# What the button that starts picking scans to delete says (the same as everywhere in the program).
SELECT_LABEL = "Select..."


class ScanHistoryPage(QWidget):
    # The global hotkey fires on the hotkey service's own thread; this
    # carries it back onto the Qt thread.
    _repeat_triggered = Signal()
    # The user picked a new Repeat Latest Scan hotkey (so it can be saved).
    repeat_hotkey_changed = Signal(object)

    def __init__(
        self,
        scan_history: ScanHistory,
        tts_service: TtsService,
        hotkey_service: HotkeyService,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.scan_history = scan_history
        self.tts_service = tts_service
        self.hotkey_service = hotkey_service

        self.repeat_hotkey: str | None = None
        self._shown_entries: list[ScanEntry] = []
        self._selected: ScanEntry | None = None
        # Which of the list, the original box and the translation box the user used last (Read Selected Scan reads it).
        self._last_pane = "list"
        # The scans checked for deleting (by id), while Select... is on.
        self._select_mode = False
        self._marked: set[int] = set()

        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 20, 20, 20)
        layout.setSpacing(12)

        header = QHBoxLayout()
        title = QLabel("Scan History", self)
        title.setStyleSheet("font-size: 14px; font-weight: bold;")
        header.addWidget(title)
        # Narrows the list to the scans with these words, and marks the words in yellow.
        self._search = QLineEdit(self)
        self._search.setPlaceholderText("Search the scans (a comma starts a new word)")
        self._search.setClearButtonEnabled(True)
        self._search.setAccessibleName("Search the scans")
        self._search.setAccessibleDescription("Show only the scans with these words in them. Separate words or sentences with commas: each one is marked in a color of its own")
        self._search.setMinimumWidth(220)
        self._search.textChanged.connect(lambda _text: self._refresh())
        header.addWidget(self._search)
        header.addStretch()
        header.addWidget(QLabel(f"{REPEAT_HOTKEY_NAME}:", self))
        self._hotkey_button = HotkeyButton(DEFAULT_HOTKEY_LABEL, self)
        self._hotkey_button.setAccessibleName(f"Hotkey for {REPEAT_HOTKEY_NAME}")
        self._hotkey_button.setAccessibleDescription("Set a hotkey that speaks the latest scan again")
        self._hotkey_capture = HotkeyCapture(
            hotkey_service,
            self._hotkey_button,
            name=lambda: REPEAT_HOTKEY_NAME,
            current_hotkey=lambda: self.repeat_hotkey,
            on_new_hotkey=self._on_new_repeat_hotkey,
            parent=self,
            on_clear_hotkey=lambda: self._on_new_repeat_hotkey(None),
        )
        header.addWidget(self._hotkey_button)
        header.addSpacing(24)
        # Top right: Select... starts picking scans to delete; then Delete All appears to its left.
        self._delete_all_button = QPushButton("Delete All", self)
        self._delete_all_button.setStyleSheet(DANGER_BUTTON_STYLE)
        self._delete_all_button.setAccessibleDescription("Remove every scan from the history")
        self._delete_all_button.clicked.connect(self._on_delete_all_clicked)
        self._delete_all_button.hide()
        header.addWidget(self._delete_all_button)
        self._select_button = QPushButton(SELECT_LABEL, self)
        self._select_button.setAccessibleDescription(
            "Pick scans in the list to delete them. Check the ones to delete, then press this again"
        )
        self._select_button.clicked.connect(self._on_select_clicked)
        header.addWidget(self._select_button)
        self._cancel_select_button = QPushButton("Cancel", self)
        self._cancel_select_button.setAccessibleDescription("Stop picking scans to delete, without deleting any")
        self._cancel_select_button.clicked.connect(lambda: self._set_select_mode(False))
        self._cancel_select_button.hide()
        header.addWidget(self._cancel_select_button)
        layout.addLayout(header)
        # The history is not kept between runs.
        keep_note = QLabel("The scan history is deleted when the program closes, unless you save it with Save History.", self)
        keep_note.setStyleSheet(WARNING_TEXT_STYLE + " font-weight: bold;")
        keep_note.setWordWrap(True)
        layout.addWidget(keep_note)
        # Esc leaves Select... without deleting anything.
        escape = QShortcut(QKeySequence(Qt.Key.Key_Escape), self)
        escape.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
        escape.activated.connect(lambda: self._set_select_mode(False) if self._select_mode else None)

        # Dragging the handle between the list and the text box resizes them.
        splitter = QSplitter(Qt.Orientation.Vertical, self)
        splitter.setChildrenCollapsible(False)
        splitter.addWidget(self._build_table())
        self._details_panel = self._build_details()
        splitter.addWidget(self._details_panel)
        splitter.setStretchFactor(0, 1)
        splitter.setStretchFactor(1, 1)
        layout.addWidget(splitter, 1)

        self.first_focus_widget = self._table

        # Clicking the page's empty background takes focus off whatever had
        # it, so the selected row dims to grey (see _on_focus_changed).
        self.setFocusPolicy(Qt.FocusPolicy.ClickFocus)
        self._set_row_highlight_kept(False)
        QApplication.instance().focusChanged.connect(self._on_focus_changed)

        self._repeat_triggered.connect(self.repeat_latest)
        self.scan_history.subscribe(self._refresh)
        self._refresh()

    # -- building ---------------------------------------------------------

    def _build_table(self) -> QTableWidget:
        self._table = QTableWidget(0, 4, self)
        self._table.setTabKeyNavigation(False)  # Tab leaves the table (the arrow keys move inside it); it does not walk every cell.
        self._table.setHorizontalHeaderLabels(["Time", "Area", "Text", "Delete"])
        self._table.setAccessibleName("Scan history")
        self._table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self._table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self._table.setWordWrap(False)
        self._table.verticalHeader().hide()
        # Every column can be dragged wider or narrower by its header edge;
        # Text also takes up whatever width is left over.
        header = self._table.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        header.setStretchLastSection(False)
        header.setSectionResizeMode(_COLUMN_TEXT, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(_COLUMN_DELETE, QHeaderView.ResizeMode.ResizeToContents)
        # The Delete column is only there while picking scans to delete.
        self._table.setColumnHidden(_COLUMN_DELETE, True)
        self._table.setColumnWidth(_COLUMN_TIME, 90)
        self._table.setColumnWidth(_COLUMN_AREA, 170)
        header.setStyleSheet(TABLE_HEADER_STYLE)
        self._table.itemSelectionChanged.connect(self._on_selection_changed)
        self._table.itemChanged.connect(self._on_item_checked)

        # Shown over the empty list. A table can't show placeholder text on
        # its own, so this sits in its viewport, sized to fill it.
        self._empty_label = QLabel(EMPTY_HISTORY_TEXT, self._table.viewport())
        self._empty_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._empty_label.setWordWrap(True)
        self._empty_label.setStyleSheet("color: #777777;")
        self._table.viewport().installEventFilter(self)
        return self._table

    def eventFilter(self, watched, event) -> bool:
        if watched is self._table.viewport() and event.type() == QEvent.Type.Resize:
            self._empty_label.setGeometry(self._table.viewport().rect())
        return super().eventFilter(watched, event)

    def _build_details(self) -> QWidget:
        panel = QWidget(self)
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(0, 0, 0, 0)

        layout.addWidget(QLabel("Selected Scan:", panel))
        # A scan that was translated is shown in two halves: what was read on the left, and the translation
        # (the text that is spoken, which can be edited) on the right.
        halves = QSplitter(Qt.Orientation.Horizontal, panel)
        halves.setChildrenCollapsible(False)
        self._original_panel = QWidget(halves)
        original_layout = QVBoxLayout(self._original_panel)
        original_layout.setContentsMargins(0, 0, 0, 0)
        self._original_caption = QLabel(self._original_panel)
        self._original_caption.setStyleSheet(SECONDARY_TEXT_STYLE)
        original_layout.addWidget(self._original_caption)
        self._original_edit = QPlainTextEdit(self._original_panel)
        self._original_edit.setReadOnly(True)
        self._original_edit.setAccessibleName("Original text of the selected scan")
        original_layout.addWidget(self._original_edit, 1)
        halves.addWidget(self._original_panel)
        self._text_panel = QWidget(halves)
        text_layout = QVBoxLayout(self._text_panel)
        text_layout.setContentsMargins(0, 0, 0, 0)
        self._text_caption = QLabel("Translation:", self._text_panel)
        self._text_caption.setStyleSheet(SECONDARY_TEXT_STYLE)
        text_layout.addWidget(self._text_caption)
        self._text_edit = QPlainTextEdit(self._text_panel)
        self._text_edit.setAccessibleName("Selected scan text")
        self._text_edit.setAccessibleDescription("Edit the text before playing it again")
        self._text_edit.textChanged.connect(self._on_text_edited)
        text_layout.addWidget(self._text_edit, 1)
        halves.addWidget(self._text_panel)
        layout.addWidget(halves, 1)

        controls = QHBoxLayout()
        controls.addWidget(QLabel("Voice:", panel))
        self._voice_combo = VoiceComboBox(panel)
        self._voice_combo.setAccessibleName("Voice for the selected scan")
        self._fill_voices()
        self._voice_combo.currentIndexChanged.connect(lambda _index: self._on_voice_changed(self._voice_combo.currentData()))
        controls.addWidget(self._voice_combo)

        self._play_button = QPushButton("▶ Read Selected Scan", panel)
        # Without this a screen reader also reads the triangle symbol out.
        self._play_button.setAccessibleName("Read Selected Scan")
        self._play_button.setAccessibleDescription("Speak the selected scan's text")
        self._play_button.clicked.connect(self._on_play_clicked)
        controls.addWidget(self._play_button)

        self._copy_button = QPushButton("Copy Text", panel)
        self._copy_button.setAccessibleDescription("Copy the selected scan's text to the clipboard")
        self._copy_button.clicked.connect(self._on_copy_clicked)
        controls.addWidget(self._copy_button)

        controls.addStretch()

        self._save_button = QPushButton("Save History...", panel)
        self._save_button.setAccessibleDescription("Pick which scans to save, and save them in a text file")
        self._save_button.clicked.connect(self._on_save_clicked)
        controls.addWidget(self._save_button)

        layout.addLayout(controls)
        return panel

    # -- selection color ------------------------------------------------------

    def _pane_of(self, widget) -> str | None:
        """Which of the three places a scan is shown a widget is in: the list, the original box or the translation box."""
        for name, pane in (("list", self._table), ("original", self._original_edit), ("translation", self._text_edit)):
            if widget is not None and (widget is pane or pane.isAncestorOf(widget)):
                return name
        return None

    def _on_focus_changed(self, _old, new) -> None:
        self._last_pane = self._pane_of(new) or self._last_pane
        # Pressing Read Selected Scan or Copy Text acts on the selected row, so it
        # keeps its full highlight; focus going anywhere else (another
        # control, the page background, another tab) dims it to grey. While
        # the list itself has focus, the normal active highlight applies.
        self._set_row_highlight_kept(new in (self._play_button, self._copy_button))

    def _set_row_highlight_kept(self, kept: bool) -> None:
        palette = self._table.palette()
        active = QPalette.ColorGroup.Active
        inactive = QPalette.ColorGroup.Inactive
        if kept:
            highlight = palette.color(active, QPalette.ColorRole.Highlight)
            text = palette.color(active, QPalette.ColorRole.HighlightedText)
        else:
            highlight, text = DIMMED_HIGHLIGHT, DIMMED_HIGHLIGHT_TEXT
        palette.setColor(inactive, QPalette.ColorRole.Highlight, highlight)
        palette.setColor(inactive, QPalette.ColorRole.HighlightedText, text)
        self._table.setPalette(palette)

    # -- list -------------------------------------------------------------

    def _refresh(self) -> None:
        """Rebuild the list from the history. If the newest scan was
        selected, the selection follows to the new newest one (unless its
        text is being edited); an older scan the user picked stays
        selected; with nothing left to keep, the newest gets selected."""
        selected = self._selected
        was_newest = bool(self._shown_entries) and selected is self._shown_entries[0]
        if was_newest and not self._text_edit.hasFocus():
            selected = None
        self._shown_entries = [entry for entry in self.scan_history.entries() if self._matches(entry)]

        self._table.blockSignals(True)
        self._table.setRowCount(len(self._shown_entries))
        for row, entry in enumerate(self._shown_entries):
            self._table.setItem(row, _COLUMN_TIME, QTableWidgetItem(entry.time.strftime("%H:%M:%S")))
            self._table.setItem(row, _COLUMN_AREA, QTableWidgetItem(self._area_text(entry)))
            self._table.setItem(row, _COLUMN_TEXT, self._text_item(entry))
            delete_item = QTableWidgetItem()
            delete_item.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsUserCheckable)
            delete_item.setCheckState(Qt.CheckState.Checked if id(entry) in self._marked else Qt.CheckState.Unchecked)
            self._table.setItem(row, _COLUMN_DELETE, delete_item)
        self._table.blockSignals(False)

        self._table.blockSignals(True)
        empty = not self._shown_entries
        self._empty_label.setText(NO_MATCH_TEXT if self._search_words() and self.scan_history.entries() else EMPTY_HISTORY_TEXT)
        self._empty_label.setVisible(empty)
        # The placeholder text isn't focusable, so a screen reader hears it
        # as part of the (empty) list instead.
        self._table.setAccessibleDescription(self._empty_label.text() if empty else "")

        if selected in self._shown_entries:
            self._table.selectRow(self._shown_entries.index(selected))
        elif self._shown_entries:
            self._table.selectRow(0)
        self._table.blockSignals(False)
        self._update_select_button()
        # Called directly: when the highlighted row number doesn't change
        # (row 0 before and after a new scan), Qt sends no selection signal.
        self._on_selection_changed()

    def _search_words(self) -> list[str]:
        """The words searched for: what is typed, cut at each comma (a word can be a whole sentence)."""
        return [word.strip().lower() for word in self._search.text().split(",") if word.strip()]

    def _matches(self, entry: ScanEntry) -> bool:
        words = self._search_words()
        if not words:
            return True
        text = f"{entry.area_label} {entry.text} {entry.original_text}".lower()
        return any(word in text for word in words)

    @staticmethod
    def _word_color(word: str) -> QColor:
        """A light color of its own for a searched word: the same word always gets the same color."""
        hue = zlib.crc32(word.encode("utf-8")) % 360
        return QColor.fromHsl(hue, 200, 190)

    def _text_item(self, entry: ScanEntry) -> QTableWidgetItem:
        if entry.text:
            # Only what is read aloud; a translated scan says so in its Area column.
            text = " ".join(entry.text.split())
            item = QTableWidgetItem(text)
            found = next((word for word in self._search_words() if word in text.lower()), None)
            if found is not None:
                item.setBackground(self._word_color(found))
                item.setForeground(Qt.GlobalColor.black)
            return item
        item = QTableWidgetItem(NO_TEXT_LABEL)
        item.setForeground(Qt.GlobalColor.gray)
        return item

    @staticmethod
    def _area_text(entry: ScanEntry) -> str:
        return f"{entry.area_label} (translated)" if entry.translation else entry.area_label

    def _on_selection_changed(self) -> None:
        rows = self._table.selectionModel().selectedRows()
        self._show_entry(self._shown_entries[rows[0].row()] if rows else None)

    def _show_entry(self, entry: ScanEntry | None) -> None:
        self._selected = entry
        has_entry = entry is not None
        for widget in (self._text_edit, self._voice_combo, self._play_button, self._copy_button):
            widget.setEnabled(has_entry)

        self._text_edit.blockSignals(True)
        self._text_edit.setPlainText(entry.text if has_entry else "")
        self._text_edit.blockSignals(False)
        self._highlight_replaced_parts(entry.replaced_spans if has_entry else [])
        translated = has_entry and bool(entry.translation)
        self._original_panel.setVisible(translated)
        self._text_caption.setVisible(translated)
        if translated:
            source, _, target = entry.translation.partition(" to ")
            self._original_caption.setText(f"Original text, as the OCR read it ({source}):")
            self._text_caption.setText(f"Translated to {target or entry.translation}, this is what is read aloud:")
            self._original_edit.setPlainText(entry.original_text)
            self._highlight_search(self._original_edit)

        if has_entry and entry.voice:
            index = self._voice_combo.findData(entry.voice)
            if index >= 0:
                self._voice_combo.blockSignals(True)
                self._voice_combo.setCurrentIndex(index)
                self._voice_combo.blockSignals(False)

    def refresh_voices(self) -> None:
        """Fill the voice dropdown with My Voices again, showing the selected scan's voice."""
        self._fill_voices()
        self._show_entry(self._selected)

    def _fill_voices(self) -> None:
        self._voice_combo.blockSignals(True)
        self._voice_combo.clear()
        try:
            self._voice_combo.fill(self.tts_service.list_numbered_voices())
        except RuntimeError:
            pass  # No TTS engine on this platform yet.
        self._voice_combo.blockSignals(False)

    # -- details ----------------------------------------------------------

    def _on_text_edited(self) -> None:
        if self._selected is None:
            return
        self._selected.text = self._text_edit.toPlainText()
        # The highlighted positions no longer line up once the text changes.
        self._selected.replaced_spans = []
        self._highlight_replaced_parts([])
        row = self._shown_entries.index(self._selected)
        self._table.setItem(row, _COLUMN_TEXT, self._text_item(self._selected))

    def _highlight_replaced_parts(self, spans: list[tuple[int, int]]) -> None:
        """Color the parts Text Replacement changed. Drawn over the text
        rather than stored in it, so copying or editing stays plain text."""
        highlight = QTextCharFormat()
        highlight.setBackground(QColor(REPLACED_HIGHLIGHT))
        selections = []
        for start, end in spans:
            cursor = QTextCursor(self._text_edit.document())
            cursor.setPosition(start)
            cursor.setPosition(end, QTextCursor.MoveMode.KeepAnchor)
            selection = QTextEdit.ExtraSelection()
            selection.cursor = cursor
            selection.format = highlight
            selections.append(selection)
        words = self._search_words()
        if words:
            selections += self._search_selections(self._text_edit, words)
        self._text_edit.setExtraSelections(selections)

    def _highlight_search(self, edit: QPlainTextEdit) -> None:
        edit.setExtraSelections(self._search_selections(edit, self._search_words()))

    def _search_selections(self, edit: QPlainTextEdit, words: list[str]) -> list:
        """Every place the searched words are in the text, each word marked in its own color."""
        text = edit.toPlainText().lower()
        selections = []
        for word in words:
            highlight = QTextCharFormat()
            highlight.setBackground(self._word_color(word))
            highlight.setForeground(QColor("#000000"))
            start = text.find(word)
            while start >= 0:
                cursor = QTextCursor(edit.document())
                cursor.setPosition(start)
                cursor.setPosition(start + len(word), QTextCursor.MoveMode.KeepAnchor)
                selection = QTextEdit.ExtraSelection()
                selection.cursor = cursor
                selection.format = highlight
                selections.append(selection)
                start = text.find(word, start + len(word))
        return selections

    def _on_voice_changed(self, voice: str | None) -> None:
        if self._selected is not None and voice:
            self._selected.voice = voice

    def _on_play_clicked(self) -> None:
        """Reads what the user picked last: the scan in the list, the original box or the translation box (the
        part of it that is selected, when some is)."""
        entry = self._selected
        if entry is None:
            return
        edit = {"original": self._original_edit, "translation": self._text_edit}.get(self._last_pane)
        if edit is None or (edit is self._original_edit and not entry.translation):
            self._play(entry)
            return
        text = edit.textCursor().selectedText().replace("\u2029", "\n") or edit.toPlainText()
        try:
            speak_text(self.tts_service, text, entry.voice, speed=entry.speed)
        except Exception as error:
            logging.error("Scan history: reading the scan aloud failed: %s", error)

    # -- Select... and deleting -------------------------------------------

    def _on_item_checked(self, item: QTableWidgetItem) -> None:
        """A scan's Delete box was checked or unchecked."""
        if item.column() != _COLUMN_DELETE or item.row() >= len(self._shown_entries):
            return
        key = id(self._shown_entries[item.row()])
        if item.checkState() == Qt.CheckState.Checked:
            self._marked.add(key)
        else:
            self._marked.discard(key)
        self._update_select_button()

    def _on_select_clicked(self) -> None:
        if not self._select_mode:
            self._set_select_mode(True)
            return
        doomed = [entry for entry in self.scan_history.entries() if id(entry) in self._marked]
        if not doomed:
            return
        which = "this scan" if len(doomed) == 1 else f"these {len(doomed)} scans"
        answer = QMessageBox.question(
            self,
            "Delete Scans",
            f"Delete {which} from the history?\nThis can't be undone.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        self._marked.clear()
        self.scan_history.remove(doomed)
        self._set_select_mode(False)

    def _on_delete_all_clicked(self) -> None:
        answer = QMessageBox.question(
            self,
            "Delete All",
            "Remove every scan from the history?\nThis can't be undone.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer == QMessageBox.StandardButton.Yes:
            self._marked.clear()
            self.scan_history.clear()
            self._set_select_mode(False)

    def _set_select_mode(self, on: bool) -> None:
        """While picking scans to delete, only the list is usable: the rest is greyed out."""
        if on == self._select_mode:
            return
        self._select_mode = on
        if not on:
            self._marked.clear()
        # The focus goes to the list first: a focused control that is disabled or hidden would drop it on the sidebar.
        self._table.setFocus()
        self._table.setColumnHidden(_COLUMN_DELETE, not on)
        self._delete_all_button.setVisible(on)
        self._cancel_select_button.setVisible(on)
        for widget in (self._search, self._hotkey_button, self._details_panel):
            widget.setEnabled(not on)
        self._refresh()
        self._update_select_button()

    def _update_select_button(self) -> None:
        if not self._select_mode:
            self._select_button.setText(SELECT_LABEL)
            self._select_button.setStyleSheet("")
            self._select_button.setEnabled(bool(self.scan_history.entries()))
            return
        # Red only once it really deletes.
        self._select_button.setStyleSheet(DANGER_BUTTON_STYLE)
        self._select_button.setText(f"Delete Selected ({len(self._marked)})")
        self._select_button.setEnabled(bool(self._marked))

    def _on_save_clicked(self) -> None:
        entries = self.scan_history.entries()
        if not entries:
            return
        dialog = SaveHistoryDialog(entries, self)
        if dialog.exec() != SaveHistoryDialog.DialogCode.Accepted:
            return
        os.makedirs(APP_DOCUMENTS_DIR, exist_ok=True)
        path, _ = QFileDialog.getSaveFileName(
            self,
            "Save History",
            os.path.join(APP_DOCUMENTS_DIR, f"History_{datetime.now():%Y-%m-%d_%H-%M-%S}.txt"),
            "Text files (*.txt)",
        )
        if not path:
            return
        try:
            with open(path, "w", encoding="utf-8") as handle:
                handle.write(format_entries(dialog.checked(), **dialog.include_options()))
        except OSError as error:
            QMessageBox.critical(self, "Save History", f"Couldn't save the history:\n{error}")

    def _on_copy_clicked(self) -> None:
        if self._selected is not None:
            QApplication.clipboard().setText(self._selected.text)

    def repeat_latest(self) -> None:
        """What the Repeat Latest Scan hotkey does: speak the newest scan
        again, with any edits made to it here."""
        latest = self.scan_history.latest()
        if latest is not None:
            self._play(latest)

    def _play(self, entry: ScanEntry) -> None:
        try:
            speak_text(self.tts_service, entry.text, entry.voice, speed=entry.speed)
        except Exception as error:
            logging.error("Scan history: reading the scan aloud failed: %s", error)

    # -- repeat-latest hotkey ---------------------------------------------

    @property
    def hotkey_capture(self) -> HotkeyCapture:
        return self._hotkey_capture

    def set_repeat_hotkey(self, hotkey: str | None) -> None:
        """Set the Repeat Latest Scan hotkey (None clears it). If it can't
        be registered, the page is left with no hotkey."""
        if self.repeat_hotkey is not None:
            self.hotkey_service.unregister(self.repeat_hotkey)
            self.repeat_hotkey = None
        if hotkey is not None and self.hotkey_service.register(
            hotkey, self._repeat_triggered.emit, lambda: REPEAT_HOTKEY_NAME, lambda taken: self._on_new_repeat_hotkey(without(self.repeat_hotkey, taken))
        ):
            self.repeat_hotkey = hotkey
        self._hotkey_button.set_hotkey(self.repeat_hotkey, DEFAULT_HOTKEY_LABEL)

    def _on_new_repeat_hotkey(self, hotkey: str | None) -> None:
        self.set_repeat_hotkey(hotkey)
        self.repeat_hotkey_changed.emit(self.repeat_hotkey)

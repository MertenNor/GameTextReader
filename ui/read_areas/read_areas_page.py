"""The Read Areas tab: the list of areas on the left, and everything about the picked area on the right."""
import logging
import re

from PySide6.QtCore import QEvent, QPropertyAnimation, QRect, Qt, QTimer, Signal
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent, QGuiApplication, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QSpinBox,
    QTableWidget,
    QVBoxLayout,
    QWidget,
)

from services.automation import selected_text_service
from services.layouts import layout_service
from services.ocr import ocr_service
from services.translation import translation_service
from services.speech import tts_service as tts_service_module
from services.ocr.ocr_preferences import online_note_text
from services.hotkeys.hotkey_service import HotkeyService
from services.layouts.layout_service import AreaSnapshot
from services.automation.read_service import ReadResult
from services.automation.text_filter_service import TextFilters
from services.speech.tts_service import SPEED_DEFAULT, SPEED_MAX, SPEED_MIN
from ui.read_areas.status_line import StatusLine
from services.automation.text_replacement_service import TextReplacements
from services.speech.tts_service import TtsService
from ui.read_areas.area_row_base import AreaRowBase
from ui.read_areas.auto_read_area_row import AutoReadAreaRow
from ui.constants import ADD_BUTTON_STYLE, GREEN_BUTTON_STYLE, TOP_BUTTONS_GAP, TILE_LIST_WIDTH, DANGER_BUTTON_STYLE, WARNING_COLOR, WARNING_TEXT_STYLE, TRANSLATION_GREEN_BG, TRANSLATION_GREEN_LINE, TRANSLATION_GREEN_TEXT
from ui.widgets.delete_mode_look import strike_tile
from ui.read_areas.image_processing_dialog import ImageProcessingDialog
from ui.read_areas.read_area_row import ReadAreaRow
from ui.read_areas.read_areas_editor_overlay import ReadAreasEditorOverlay
from ui.read_areas.area_choice_button import AreaChoiceButton
from ui.widgets.locked_notice import LockedClickCover
from ui.widgets.popup_text import bold
from ui.read_areas.area_kind_pictures import AreaKindPicture
from ui.read_areas.screen_sketch import ScreenSketch, is_outside_screens, moved_into_screen
from ui.settings.settings_page import SettingsPage
from ui.voices.voice_columns import VoiceComboBox

# Matches both this app's own "Quick Read Area N" naming and a legacy
# layout file's "Auto Read N" naming, so numbering keeps advancing sensibly
# whichever a loaded row's name happens to be.
_QUICK_READ_NUMBER_RE = re.compile(r"(?:Quick Read Area|Text Area|Selected Text Area|Auto Read) (\d+)$")
_READ_AREA_NUMBER_RE = re.compile(r"Read Area (\d+)$")

SAME_LANGUAGE_TEXT = "Same as Add-on"
SAME_ENGINE_TEXT = "Default"

# The page itself is never explicitly styled, so it shows Qt's default window
# gray. The table used to blend into that (unstyled QLabels for the header,
# same as everywhere else); matching it explicitly here so it doesn't stand
# out as a separate white box now that it's a real QTableWidget.
PAGE_BACKGROUND = "#f0f0f0"

NAME_WIDTH = 160
HOTKEY_WIDTH = 150
# The list of areas is this wide; the details take the rest.
LIST_WIDTH = TILE_LIST_WIDTH
# The list grows for a long hotkey: the name keeps at least this, and the list stops growing at the maximum.
NAME_MIN_WIDTH = 140
MAX_LIST_WIDTH = 820
# Room for the list's frame and scroll bar.
LIST_EXTRA = 30
# What a tile has besides its name and its hotkey button: the "Hotkey:" label, the margins and the space between.
TILE_FIXED_WIDTH = 90
VOICE_WIDTH = 140
SPEED_WIDTH = 90
TRANSLATE_WIDTH = 80
SETTINGS_WIDTH = 100
DELETE_WIDTH = 60
DELETE_AREAS_LABEL = "Delete..."
# The groups the list is in, in order, and what their headings say.
# The order of the groups in the list is the order of their numbers, the same as in the New Area window: Quick Read
# Areas, then Read Areas (one group for each page, GROUP_READ + the page), then Clipboard / Selected Text. The text group
# is a high number so it stays last however many pages there are.
GROUP_QUICK, GROUP_READ, GROUP_TEXT = 0, 1, 1000
# How long after the Area Editor opens for a new Read Area its box lights up once.
NEW_BOX_FLASH_DELAY_MS = 250
GROUP_NAMES = {GROUP_QUICK: "Quick Read Area", GROUP_TEXT: "Clipboard / Selected Text", GROUP_READ: "Read Area"}
# What a text area reads, besides the selected text (see selected_text_service).
CLIPBOARD_SOURCE = "clipboard"
ROW_HEIGHT = 66
# Space between neighboring fields in an area row (split either side), and
# above/below them.
CELL_GAP = 6
CELL_GAP_VERTICAL = 5
DIVIDER_ROW_HEIGHT = 38
# The name inside a tile: bold text with no box of its own (a line shows under it while it is being typed in).
# The line under a tile's name shows the name can be renamed (double-click or right-click it).
TILE_NAME_STYLE = (
    "QLineEdit { border: none; background: transparent; font-weight: bold; font-size: 15px; padding: 0; }"
)

# No separate Area column for either area type: Quick Read Areas don't have
# one at all (see AutoReadAreaRow's docstring), and a Read Area's box is only
# ever set/moved through the "Edit Read Areas" button, never a per-row
# control - so both types fit the same columns.
NAME_COL, HOTKEY_COL, VOICE_COL, SPEED_COL, TRANSLATE_COL, SETTINGS_COL, DELETE_COL = range(7)
NUM_COLUMNS = 7


class ReadAreasPage(QWidget):
    # Whether areas are being picked to delete (each tile shows a box at its left).
    _delete_mode = False
    # (area name, spoken text, voice name or None, speed percent,
    # replaced parts as (start, end) spans within the text)
    scan_finished = Signal(str, str, object, int, object, str, str, str)
    # An area was added, removed or renamed (e.g. so lists of areas update).
    areas_changed = Signal()
    # The translation line above the areas was pressed.
    open_translation_requested = Signal()
    # (old name, new name)
    area_renamed = Signal(str, str)

    def __init__(
        self,
        hotkey_service: HotkeyService,
        tts_service: TtsService,
        settings_page: SettingsPage,
        parent: QWidget | None = None,
        text_replacements: TextReplacements | None = None,
        text_filters: TextFilters | None = None,
    ) -> None:
        super().__init__(parent)

        self.hotkey_service = hotkey_service
        self.tts_service = tts_service
        self.settings_page = settings_page
        self.text_replacements = text_replacements
        self.text_filters = text_filters
        self._active_row: AreaRowBase | None = None
        # A Read Area that was just made: the editor that opens for it makes its box blink.
        self._new_row_to_flash: AreaRowBase | None = None
        # While the settings panel is being filled in, so its controls don't act on what is put into them.
        self._filling = False
        # The last mouse press handled (see _on_mouse_pressed).
        self._last_press: tuple[int, object] | None = None
        # Looks at a language about to be translated from, against the OCR language: (language code, the area's OCR
        # engine) -> False when the user cancelled. Set by the main window.
        self.source_check = None
        # Kept as one flat list, in the order of the groups (Quick Read Area rows, then Read Area rows, then
        # Clipboard / Selected Text rows) - every other
        # place in this class that used to assume "table row index" and
        # "index into this list" were the same number was rewritten to stop
        # assuming that once divider rows existed; this list itself needed
        # no such change; it never dealt in physical table rows at all.
        self._rows: list[AreaRowBase] = []
        self._next_quick_read_number = 1
        self._next_read_area_number = 1
        # The pages the Read Areas are sorted into (named in the editor's tabs).
        self._pages = ["Tab 1"]
        self._panel_animation: QPropertyAnimation | None = None
        self._read_areas_editor: ReadAreasEditorOverlay | None = None
        # The page the editor was on when it closed, to open on again.
        self._editor_page = 0
        # The areas deleted in the editor, by the key they had there, so Undo can make them again.
        self._deleted_snapshots: dict[object, AreaSnapshot] = {}
        # The editor that closed last, kept alive a little longer (see _on_editor_closed).
        self._closed_editor: ReadAreasEditorOverlay | None = None
        # Remembered for this run of the app only (no general
        # settings-persistence file exists yet for this to be written to) -
        # set via the editor's own "Always On" checkbox.
        self._freeze_editor_by_default = False

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        root.addWidget(self._build_list_column(), 1)

        # A click anywhere (not just on our own child widgets) is looked at, but only while this page is showing (see
        # showEvent and hideEvent): a filter on the whole app is run for every event in it, so a page that is not
        # showing must not have one.

    @staticmethod
    def _is_text_area(row: AreaRowBase) -> bool:
        """An area that reads text it is given (the selected text or the clipboard), not a picture."""
        return row.read_clipboard or row.ocr_engine == selected_text_service.SELECTED_TEXT

    def _on_text_source_changed(self) -> None:
        """The area reads the selected text or the clipboard, when its hotkey is pressed."""
        row = self._active_row
        if row is None or self._filling:
            return
        source = self._text_source_combo.currentData()
        if source == CLIPBOARD_SOURCE:
            row.read_clipboard = True
            row.ocr_engine = ""
        else:
            row.read_clipboard = False
            row.ocr_engine = selected_text_service.SELECTED_TEXT
            self._suggest_hotkey()
        self._text_source_note.setText(self._text_source_text(row.read_clipboard))
        logging.info("%s now reads the %s", row.name_edit.text(), "clipboard" if source == CLIPBOARD_SOURCE else "selected text")
        self.areas_changed.emit()

    def _suggest_hotkey(self) -> None:
        """Reading the selected text works by copying it, so a hotkey that types something (a letter) would replace
        the selection in a text field. A pop-up says so, once."""
        if self.settings_page.hotkey_tip_seen:
            return
        self.settings_page.mark_hotkey_tip_seen()
        box = QDialog(self)
        box.setWindowTitle("Whoops!")
        layout = QVBoxLayout(box)
        words = QLabel(
            "<b>A letter or number key as a hotkey</b> would replace the selected text in a text field.<br><br>"
            "Example:<br>Use an <b>F1</b> to <b>F12</b> key, or a <b>Ctrl</b>, <b>Alt</b> or <b>Shift</b> combination.<br><br>"
            f'<span style="color:{WARNING_COLOR}">A program run as administrator needs this app run as administrator '
            "too.</span>",
            box,
        )
        words.setTextFormat(Qt.TextFormat.RichText)
        words.setWordWrap(True)
        layout.addWidget(words)
        buttons = QHBoxLayout()
        buttons.addStretch()
        ok = QPushButton("OK", box)
        ok.setDefault(True)
        ok.clicked.connect(box.accept)
        buttons.addWidget(ok)
        layout.addLayout(buttons)
        box.exec()

    def _build_list_column(self) -> QWidget:
        column = QWidget(self)
        layout = QVBoxLayout(column)
        layout.setContentsMargins(20, 20, 20, 20)
        layout.setSpacing(0)
        layout.setAlignment(Qt.AlignmentFlag.AlignTop)

        buttons_row = QHBoxLayout()
        buttons_row.setSpacing(10)

        self._new_area_choices: dict[str, QPushButton] = {}
        self._new_area_button = QPushButton("+ New Area...", column)
        self._new_area_button.setAccessibleDescription(
            "Add a Quick Read Area, a Read Area with a box, or an area that reads selected or copied text"
        )
        self._new_area_button.setStyleSheet(ADD_BUTTON_STYLE)
        self._new_area_button.clicked.connect(self._on_new_area_clicked)
        self._new_area_button.installEventFilter(self)
        buttons_row.addWidget(self._new_area_button)

        self._edit_read_areas_button = QPushButton("Read Area Editor", column)
        self._edit_read_areas_button.setAccessibleDescription(
            "Open a full-screen editor to add or adjust every Read Area's box at once"
        )
        self._edit_read_areas_button.setStyleSheet(GREEN_BUTTON_STYLE)
        self._edit_read_areas_button.clicked.connect(self._on_edit_read_areas_clicked)
        self._edit_read_areas_button.installEventFilter(self)
        buttons_row.addWidget(self._edit_read_areas_button)

        buttons_row.addStretch()
        # Filled by place_layout_status(): the loaded layout's name, centered
        # between the buttons on either side.
        self._layout_status_slot = QHBoxLayout()
        buttons_row.addLayout(self._layout_status_slot)
        buttons_row.addStretch()
        # While everything read is translated: from and to which language.
        # A link-like button: it opens the settings of the translator in use.
        self._translation_status = QPushButton(column)
        self._translation_status.setCursor(Qt.CursorShape.PointingHandCursor)
        self._translation_status.setStyleSheet(
            f"QPushButton {{ color: {TRANSLATION_GREEN_TEXT}; background-color: {TRANSLATION_GREEN_BG}; border: 1px solid {TRANSLATION_GREEN_LINE};"
            " border-radius: 4px; padding: 3px 10px; }"
            f"QPushButton:hover {{ background-color: #eefaf1; border-color: {TRANSLATION_GREEN_TEXT}; }}"
            "QPushButton:pressed { background-color: #cfeed8; border-color: #1b7a34; }"
            "QPushButton:focus { border: 2px solid #1b7a34; }"
        )
        self._translation_status.setAccessibleDescription("Open the settings of the translator in use, in the Add-ons tab")
        self._translation_status.clicked.connect(self.open_translation_requested)
        self._translation_status.hide()
        buttons_row.addWidget(self._translation_status)

        self._cancel_delete_button = QPushButton("Cancel", column)
        self._cancel_delete_button.setAccessibleDescription("Stop picking areas to delete, without deleting any")
        self._cancel_delete_button.clicked.connect(self._exit_delete_mode)
        self._cancel_delete_button.hide()

        self._delete_areas_button = QPushButton(DELETE_AREAS_LABEL, column)
        self._delete_areas_button.setAccessibleDescription(
            "Pick areas in the list to delete them. Check the ones to delete, then press this again"
        )
        self._delete_areas_button.clicked.connect(self._on_delete_areas_clicked)
        buttons_row.addWidget(self._delete_areas_button)
        buttons_row.addWidget(self._cancel_delete_button)
        layout.addLayout(buttons_row)
        # What the app is doing: Reading..., Translating..., Generating... It sits in the gap under the buttons, so
        # the list and the panel start close under them.
        layout.addSpacing(TOP_BUTTONS_GAP // 2 - 6)
        self.status_line = StatusLine(self.tts_service, column)
        self.status_line.setMinimumHeight(self.status_line.fontMetrics().height() + 2)
        layout.addWidget(self.status_line)
        layout.addSpacing(TOP_BUTTONS_GAP // 2 - 6)

        # Esc leaves delete mode without deleting anything.
        escape = QShortcut(QKeySequence(Qt.Key.Key_Escape), self)
        escape.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
        escape.activated.connect(self._exit_delete_mode)

        # Lets MainWindow send keyboard focus straight here when Tabbing (or
        # pressing Right) in from the sidebar, instead of relying on Qt's
        # implicit (and unreliable, see main_window.py) tab-order chain.
        self.first_focus_widget = self._new_area_button

        # The list of areas on the left, everything about the picked area on the right.
        sides = QHBoxLayout()
        sides.setSpacing(16)
        table = self._build_table(column)
        table.setFixedWidth(LIST_WIDTH)
        sides.addWidget(table)
        sides.addWidget(self._build_settings_panel(), 1)
        layout.addLayout(sides, 1)

        return column

    def _build_table(self, parent: QWidget) -> QTableWidget:
        table = QTableWidget(0, NUM_COLUMNS, parent)
        table.setHorizontalHeaderLabels(["Name", "Hotkey", "Voice", "Read Speed", "Translate", "Settings", "Delete"])
        table.verticalHeader().setVisible(False)
        table.horizontalHeader().setVisible(False)
        table.setShowGrid(False)
        table.setFrameShape(QFrame.Shape.NoFrame)
        table.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        table.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        # Only the cell widgets (Name/Hotkey/Voice/Read Speed/Settings/Remove) are ever meant to
        # hold keyboard focus; the table itself is just their container, so it
        # should never become an extra, empty-sounding Tab/arrow stop of its own.
        table.setFocusPolicy(Qt.FocusPolicy.NoFocus)

        table.setAlternatingRowColors(False)
        table.verticalHeader().setDefaultSectionSize(ROW_HEIGHT)
        table.setColumnWidth(NAME_COL, NAME_WIDTH)
        table.setColumnWidth(HOTKEY_COL, HOTKEY_WIDTH)
        table.setColumnWidth(VOICE_COL, VOICE_WIDTH)
        table.setColumnWidth(SPEED_COL, SPEED_WIDTH)
        table.setColumnWidth(TRANSLATE_COL, TRANSLATE_WIDTH)
        table.setColumnWidth(SETTINGS_COL, SETTINGS_WIDTH)
        table.setColumnWidth(DELETE_COL, DELETE_WIDTH)
        # The voice, speed, translate and settings of an area are in the details on the right.
        for hidden in (VOICE_COL, SPEED_COL, TRANSLATE_COL, SETTINGS_COL):
            table.setColumnHidden(hidden, True)
        # The Delete checkboxes only show while picking areas to delete.
        table.setColumnHidden(DELETE_COL, True)
        # The name takes whatever width is left of the list.
        table.horizontalHeader().setSectionResizeMode(NAME_COL, QHeaderView.ResizeMode.Stretch)
        table.horizontalHeader().setSectionResizeMode(HOTKEY_COL, QHeaderView.ResizeMode.Fixed)
        # Lined up with the name text below it, not centered over the box.
        table.horizontalHeaderItem(NAME_COL).setTextAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        table.horizontalHeader().setStyleSheet(
            f"QHeaderView {{ background-color: {PAGE_BACKGROUND}; }}"
            f"QHeaderView::section {{ font-weight: bold; color: #000000; background-color: {PAGE_BACKGROUND};"
            " border: none; border-bottom: 1px solid #e0e0e0; padding: 4px; }"
        )
        table.setStyleSheet(
            f"QTableWidget {{ border: none; background-color: {PAGE_BACKGROUND}; gridline-color: {PAGE_BACKGROUND}; }}"
            f"QTableWidget::item {{ background-color: {PAGE_BACKGROUND}; border: none; }}"
            f"QTableCornerButton::section {{ background-color: {PAGE_BACKGROUND}; }}"
        )

        self.table = table
        return table

    def _name_taken(self, name: str, row: AreaRowBase | None = None) -> bool:
        """Whether another area (a Read Area, a Quick Read Area or a text area) already has this name."""
        wanted = name.strip().casefold()
        return any(other is not row and other.name_edit.text().strip().casefold() == wanted for other in self._rows)

    def _tell_name_taken(self, name: str) -> None:
        QMessageBox.information(
            self,
            "Name in use",
            f'Another area is already called "{name.strip()}". Every area needs a name of its own.',
        )

    def _free_name(self, kind: str, number: int) -> tuple[str, int]:
        """"Kind N" with the first N from `number` that no area has; and the number after it."""
        while self._name_taken(f"{kind} {number}"):
            number += 1
        return f"{kind} {number}", number + 1

    def _on_add_selected_text_area(self) -> None:
        name, self._next_quick_read_number = self._free_name("Text Area", self._next_quick_read_number)
        row = self._add_quick_read_row(name, text_area=True)
        row.ocr_engine = selected_text_service.SELECTED_TEXT
        self._on_settings_requested(row)
        self._suggest_hotkey()

    def _on_add_quick_read_area(self) -> None:
        name, self._next_quick_read_number = self._free_name("Quick Read Area", self._next_quick_read_number)
        self._on_settings_requested(self._add_quick_read_row(name))

    def _on_add_box_area(self) -> None:
        """A Read Area: a box that stays. It starts in the middle of the main screen, and the editor opens to put
        it where it belongs."""
        name, self._next_read_area_number = self._free_name("Read Area", self._next_read_area_number)
        row = self._add_read_area_row(name, min(self._editor_page, len(self._pages) - 1))
        primary = QGuiApplication.primaryScreen()
        center = primary.geometry().center() if primary is not None else QRect(0, 0, 1920, 1080).center()
        row.region = QRect(center.x() - 150, center.y() - 100, 300, 200)
        row.update_accessible_names(name)
        self._on_settings_requested(row)
        self.areas_changed.emit()
        if self._read_areas_editor is None:
            # The editor opens with the new box blinking, so it is plain which one was just added.
            self._new_row_to_flash = row
            self._on_edit_read_areas_clicked()
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, f"{name} was added. The Area Editor is open"))

    def _on_new_area_clicked(self) -> None:
        """Asks what the area should read, then adds it."""
        box = QDialog(self)
        box.setWindowTitle("New Area")
        layout = QVBoxLayout(box)
        title = QLabel("What should this area read?", box)
        title.setStyleSheet("font-size: 14px; font-weight: bold;")
        layout.addWidget(title)
        chosen = {"kind": None}
        buttons: dict[str, QPushButton] = {}
        choices = (
            ("Quick Read Area", "Pick a spot on the screen each time you press the hotkey. Good for things that move around.", "quick"),
            ("Read Area", "A box you draw once. Every press reads that same spot. Good for a game's text box.", "box"),
            ("Clipboard / Selected Text", "Reads the text you selected, or what you just copied. No screen picture, no OCR.", "text"),
        )
        for name, text, kind in choices:
            button = AreaChoiceButton(name, text, box)
            button.setAccessibleName(name)
            button.setAccessibleDescription(text)
            button.setMinimumSize(440, 80)
            button.setAutoDefault(False)  # Otherwise the first one looks picked when the window opens.
            picture_row = QHBoxLayout(button)
            picture_row.setContentsMargins(0, 0, 10, 0)
            picture_row.addStretch()
            picture_row.addWidget(AreaKindPicture(kind, button), 0, Qt.AlignmentFlag.AlignVCenter)
            button.clicked.connect(lambda _checked=False, kind=kind: (chosen.update(kind=kind), box.accept()))
            buttons[kind] = button
            layout.addWidget(button)
        cancel = QPushButton("Cancel", box)
        cancel.setAutoDefault(False)
        cancel.clicked.connect(box.reject)
        layout.addWidget(cancel, 0, Qt.AlignmentFlag.AlignRight)
        self._new_area_choices = buttons  # While the window is up, for the start guide to point into it.
        answer = box.exec()
        self._new_area_choices = {}
        if answer != QDialog.DialogCode.Accepted:
            self._new_area_button.setFocus()
            return
        {"quick": self._on_add_quick_read_area, "box": self._on_add_box_area, "text": self._on_add_selected_text_area}[
            chosen["kind"]
        ]()
        if self._active_row is not None:
            self._active_row.name_edit.setFocus()

    def _divider_groups(self) -> list[int]:
        """The groups that have a heading in the list: all the groups that have areas, but only once there is more
        than one (a single group needs no heading)."""
        groups = sorted({row.group for row in self._rows})
        return groups if len(groups) > 1 else []

    def _divider_position(self, group: int, present: list[int]) -> int:
        """Where a group's heading row is in the table: after the areas and the headings of the groups before it."""
        return sum(1 for row in self._rows if row.group < group) + sum(1 for other in present if other < group)

    def _insert_row_in_group(self, row: AreaRowBase, group: int) -> None:
        """Puts a new area at the end of its group, and the headings in where they are now needed. Insert at a
        given row shifts the later rows down without touching their widgets (they must never be detached and put
        back: that deletes them)."""
        row.group = group
        before = self._divider_groups()
        index = sum(1 for other in self._rows if other.group <= group)
        self._rows.insert(index, row)
        self._insert_row_widgets(row, index + sum(1 for other in before if other <= group))
        present = list(before)
        for needed in self._divider_groups():
            if needed not in present:
                self._insert_divider_row(self._group_title(needed), self._divider_position(needed, present), needed)
                present.append(needed)

    def _add_quick_read_row(self, name: str, text_area: bool = False) -> AutoReadAreaRow:
        """A Quick Read Area, or (text_area) an area that reads the selected text or the clipboard."""
        row = AutoReadAreaRow(
            name,
            self.hotkey_service,
            self.tts_service,
            self.settings_page,
            self,
            self.text_replacements,
            self.text_filters,
        )
        row.settings_requested.connect(self._on_settings_requested)
        row.delete_checkbox.toggled.connect(lambda checked, r=row: self._on_delete_ticked(r, checked))
        row.read_finished.connect(self._on_row_read_finished)
        row.hotkey_changed.connect(lambda: QTimer.singleShot(0, self._fit_list_width))
        self._watch_name(row)
        self._insert_row_in_group(row, GROUP_TEXT if text_area else GROUP_QUICK)
        return row

    def _add_read_area_row(self, name: str, page: int = 0) -> ReadAreaRow:
        row = ReadAreaRow(
            name,
            self.hotkey_service,
            self.tts_service,
            self.settings_page,
            self,
            self.text_replacements,
            self.text_filters,
        )
        row.settings_requested.connect(self._on_settings_requested)
        row.delete_checkbox.toggled.connect(lambda checked, r=row: self._on_delete_ticked(r, checked))
        row.read_finished.connect(self._on_row_read_finished)
        row.hotkey_changed.connect(lambda: QTimer.singleShot(0, self._fit_list_width))
        self._watch_name(row)
        row.page = page
        self._insert_row_in_group(row, GROUP_READ + page)
        return row

    def pages(self) -> list[str]:
        return list(self._pages)

    def set_pages(self, names: list[str]) -> None:
        """The pages of a loaded layout (before its areas are added)."""
        # A layout saved before the pages were called tabs has "Page 1" and so on.
        self._pages = [re.sub(r"^Page (\d+)$", r"Tab \1", name) for name in names] or ["Tab 1"]

    def _group_title(self, group: int) -> str:
        """The heading of a group in the list: a Read Area group says which tab it is, but only when there are two or more tabs."""
        if group in (GROUP_QUICK, GROUP_TEXT):
            return GROUP_NAMES[group]
        if len(self._pages) < 2:
            return GROUP_NAMES[GROUP_READ]  # With a single tab there is no need to say which one.
        page = group - GROUP_READ
        return f"Read Area ({self._pages[page] if page < len(self._pages) else 'Tab ' + str(page + 1)})"

    def _refresh_divider_titles(self) -> None:
        for physical_row in range(self.table.rowCount()):
            divider = self.table.cellWidget(physical_row, 0)
            group = divider.property("group") if divider is not None else None
            if group is not None:
                divider.findChild(QLabel).setText(self._group_title(group))

    def _on_pages_edited(self, names: object, removed: int) -> None:
        """The editor's tabs changed: a page was added, renamed, or (removed >= 0) deleted, which it only does for
        an empty one."""
        if removed >= 0:
            for row in self._rows:
                if getattr(row, "page", 0) > removed:
                    row.page -= 1
                    row.group -= 1
            for physical_row in range(self.table.rowCount()):
                divider = self.table.cellWidget(physical_row, 0)
                group = divider.property("group") if divider is not None else None
                if group is not None and GROUP_READ + removed < group < GROUP_TEXT:
                    divider.setProperty("group", group - 1)
        self._pages = list(names)
        self._refresh_divider_titles()
        self.areas_changed.emit()

    def _insert_divider_row(self, label_text: str, physical_row: int | None = None, group: int | None = None) -> None:
        if physical_row is None:
            physical_row = self.table.rowCount()
        self.table.insertRow(physical_row)
        self.table.setRowHeight(physical_row, DIVIDER_ROW_HEIGHT)
        self.table.setSpan(physical_row, 0, 1, NUM_COLUMNS)

        divider = QWidget(self.table)
        divider.setProperty("group", group)
        layout = QHBoxLayout(divider)
        layout.setContentsMargins(4, 0, 4, 0)
        layout.setSpacing(8)
        label = QLabel(label_text, divider)
        label.setStyleSheet("font-weight: bold; font-size: 16px; color: #000000;")
        layout.addWidget(label)
        line = QFrame(divider)
        line.setFrameShape(QFrame.Shape.HLine)
        line.setStyleSheet("color: #000000;")
        layout.addWidget(line, 1)

        self.table.setCellWidget(physical_row, 0, divider)

    def _insert_row_widgets(self, row: AreaRowBase, physical_row: int | None = None) -> None:
        # Defaults to appending at the very end (a Read Area addition, which
        # always goes last). An explicit physical_row lets a Quick Read
        # addition insert before already-placed Read Area rows instead -
        # QTableWidget.insertRow() at that index shifts everything after it
        # down on its own, without touching those rows' widgets at all.
        if physical_row is None:
            physical_row = self.table.rowCount()
        self.table.insertRow(physical_row)
        self.table.setRowHeight(physical_row, ROW_HEIGHT)
        # The name and the hotkey are one tile (a bordered card) over both columns, so every tile sizes its own hotkey
        # part; the other fields sit in a holder with a little space around them.
        tile = None
        for col, widget in enumerate(row.cell_widgets):
            if col == NAME_COL:
                tile = QWidget(self.table)
                tile.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
                tile.setObjectName("tile")
                tile_layout = QHBoxLayout(tile)
                tile_layout.setContentsMargins(12, 6, 8, 6)
                tile_layout.setSpacing(8)
                # The box that ticks the area for deleting is at the left of the tile, shown only while picking areas
                # to delete.
                tile_layout.addWidget(row.delete_checkbox, 0, Qt.AlignmentFlag.AlignVCenter)
                row.delete_checkbox.hide()
                # The name, a black line under it and the voice below it on the left; the hotkey is in the middle
                # of the tile's height on the right.
                name_side = QVBoxLayout()
                name_side.setSpacing(0)
                name_side.addWidget(widget)
                widget.setMinimumWidth(60)
                underline_row = QHBoxLayout()
                underline_row.setContentsMargins(0, 0, 0, 0)
                underline = QFrame(tile)
                underline.setFixedHeight(1)
                underline.setStyleSheet("QFrame { border: none; background-color: #000000; }")
                underline_row.addWidget(underline, 85)
                underline_row.addStretch(15)
                name_side.addLayout(underline_row)
                name_side.addWidget(row.sub_label)
                tile_layout.addLayout(name_side, 1)
                widget.setStyleSheet(TILE_NAME_STYLE)
                self.table.setCellWidget(physical_row, NAME_COL, tile)
                self.table.setSpan(physical_row, NAME_COL, 1, 2)
            elif col == HOTKEY_COL:
                hotkey_label = QLabel("Hotkey:", tile)
                hotkey_label.setStyleSheet("border: none; background: transparent;")
                tile_layout.addWidget(hotkey_label, 0, Qt.AlignmentFlag.AlignVCenter)
                tile_layout.addWidget(widget, 0, Qt.AlignmentFlag.AlignVCenter)
            elif col == DELETE_COL:
                pass  # In the tile, at the left (see above).
            else:
                holder = QWidget(self.table)
                holder.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
                holder_layout = QHBoxLayout(holder)
                holder_layout.setContentsMargins(CELL_GAP // 2, CELL_GAP_VERTICAL, CELL_GAP // 2, CELL_GAP_VERTICAL)
                holder_layout.addWidget(widget)
                if col == TRANSLATE_COL:
                    holder_layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
                self.table.setCellWidget(physical_row, col, holder)
            widget.installEventFilter(self)
        row.active_changed.connect(lambda _on, row=row: self._style_tile(row, getattr(row, "tile_picked", False)))
        self._style_tile(row, False)
        QTimer.singleShot(0, self._fit_list_width)

    def _fit_list_width(self) -> None:
        """The list is wide enough for the tile with the longest hotkey (up to a limit). Every tile sizes its own
        hotkey part, so the others keep theirs."""
        need = max((row.hotkey_button.sizeHint().width() for row in self._rows if row.hotkey), default=0) + NAME_MIN_WIDTH + TILE_FIXED_WIDTH
        self.table.setFixedWidth(min(max(LIST_WIDTH, need + LIST_EXTRA), MAX_LIST_WIDTH))

    @staticmethod
    def _translation_enabled() -> bool:
        return translation_service.is_available()

    def refresh_translation_column(self) -> None:
        """Shows the Translate column (and the languages in each area's settings) only while translation is
        enabled (a translator is on in Add-ons)."""
        enabled = self._translation_enabled()
        if hasattr(self, "_translation_group"):
            self._translation_group.setVisible(enabled and self._active_row is not None)

    def set_translation_status(self, text: str) -> None:
        """"" hides it."""
        self._translation_status.setText(text)
        self._translation_status.setVisible(bool(text))

    def place_layout_status(self, status: QWidget) -> None:
        """Show the loaded layout's name (owned by the main window) in the
        middle of this page's button row."""
        self._layout_status_slot.addWidget(status)

    def clear_areas(self) -> None:
        self._exit_delete_mode()
        self._close_panel()
        for row in list(self._rows):
            row.remove()
        self._rows.clear()
        self.table.setRowCount(0)
        self._next_quick_read_number = 1
        self._next_read_area_number = 1
        self._pages = ["Tab 1"]
        self.areas_changed.emit()

    def add_area_from_snapshot(self, snapshot: AreaSnapshot) -> AreaRowBase:
        """Creates a row from a saved AreaSnapshot (native or legacy-imported)
        and applies every field except the hotkey - the caller registers that
        itself via row.apply_saved_hotkey(), since only it knows what to do
        with a hotkey that fails to register (e.g. report it as skipped)."""
        if snapshot.area_type == layout_service.AREA_TYPE_READ_AREA:
            row = self._add_read_area_row(snapshot.name, min(max(snapshot.page, 0), len(self._pages) - 1))
            match = _READ_AREA_NUMBER_RE.search(snapshot.name)
            if match:
                self._next_read_area_number = max(self._next_read_area_number, int(match.group(1)) + 1)
        else:
            row = self._add_quick_read_row(
                snapshot.name, text_area=snapshot.read_clipboard or snapshot.ocr_engine == selected_text_service.SELECTED_TEXT
            )
            match = _QUICK_READ_NUMBER_RE.search(snapshot.name)
            if match:
                self._next_quick_read_number = max(self._next_quick_read_number, int(match.group(1)) + 1)
            row.freeze_screen = snapshot.freeze_screen
            row.minimize_before_capture = snapshot.minimize_before_capture
            row.process_freeze_screen = snapshot.process_freeze_screen

        if snapshot.region is not None:
            x, y, width, height = snapshot.region
            row.region = QRect(x, y, width, height)
        row.speed = snapshot.speed
        row.queue_next_scan = snapshot.queue_next_scan
        row.translate = snapshot.translate
        row.read_clipboard = snapshot.read_clipboard
        row.translate_from = snapshot.translate_from
        row.translate_to = snapshot.translate_to
        row.translate_hint = snapshot.translate_hint
        row.ocr_engine = snapshot.ocr_engine
        row.preprocess_enabled = snapshot.preprocess_enabled
        row.processing_settings = snapshot.processing_settings
        if snapshot.box_color:
            row.box_color = snapshot.box_color
        row.apply_saved_voice(snapshot.voice)
        row.update_accessible_names(snapshot.name)
        return row

    def area_names_using_ocr(self, engine: str) -> list[str]:
        """The names of the areas that read with this OCR engine of their own."""
        return [row.name_edit.text() for row in self._rows if row.ocr_engine == engine]

    def collect_snapshots(self) -> list[AreaSnapshot]:
        return [self._snapshot_of(row) for row in self._rows]

    @staticmethod
    def _snapshot_of(row: AreaRowBase) -> AreaSnapshot:
        is_quick_read = isinstance(row, AutoReadAreaRow)
        return AreaSnapshot(
            name=row.name_edit.text(),
            area_type=layout_service.AREA_TYPE_QUICK_READ if is_quick_read else layout_service.AREA_TYPE_READ_AREA,
            hotkey=row.hotkey,
            # A Quick Read Area's box is picked again at every use, so it is never part of the layout: it is not saved, not in the
            # preview, and moving it is not a change to the layout.
            region=(
                (row.region.x(), row.region.y(), row.region.width(), row.region.height())
                if row.region is not None and not is_quick_read
                else None
            ),
            voice=row.chosen_voice(),
            speed=row.speed,
            freeze_screen=row.freeze_screen if is_quick_read else False,
            minimize_before_capture=row.minimize_before_capture if is_quick_read else False,
            process_freeze_screen=row.process_freeze_screen if is_quick_read else False,
            queue_next_scan=row.queue_next_scan,
            translate=row.translate,
            read_clipboard=row.read_clipboard,
            translate_from=row.translate_from,
            translate_to=row.translate_to,
            translate_hint=row.translate_hint,
            ocr_engine=row.ocr_engine,
            preprocess_enabled=row.preprocess_enabled,
            processing_settings=row.processing_settings,
            box_color=None if is_quick_read else row.box_color,
            page=0 if is_quick_read else getattr(row, "page", 0),
        )

    def _on_edit_read_areas_clicked(self) -> None:
        if self._read_areas_editor is not None:
            self._read_areas_editor.close()
            return

        if self.hotkey_service.is_suspended():
            # Some other overlay (a Quick Read Area's picker) is already
            # open - refuse to open a second one on top of it.
            return

        # The Area Editor hotkey goes on working, so the same hotkey closes the editor again.
        editor_hotkey = self.settings_page.edit_area_hotkey
        self.hotkey_service.suspend_all(keep=editor_hotkey.hotkey if editor_hotkey is not None else None)

        boxes = [
            (row, row.name_edit.text(), row.region, row.box_color)
            for row in self._rows
            if isinstance(row, ReadAreaRow) and row.region is not None
        ]
        overlay = ReadAreasEditorOverlay(
            boxes,
            always_freeze=self._freeze_editor_by_default,
            pages=self._pages,
            box_pages={row: row.page for row, _name, _region, _color in boxes},
            current_page=self._editor_page,
        )
        self._read_areas_editor = overlay
        overlay.close_on_outside_click = self.settings_page.close_editor_on_outside_click
        overlay.pages_edited.connect(self._on_pages_edited)
        overlay.box_added.connect(self._on_editor_box_added)
        overlay.box_changed.connect(self._on_editor_box_changed)
        overlay.box_deleted.connect(self._on_editor_box_deleted)
        overlay.restore_box = self._restore_deleted_area
        overlay.hotkey_of = lambda row: row.hotkey
        overlay.name_change_requested.connect(self._on_editor_name_change_requested)
        overlay.name_check = self._editor_name_check
        overlay.read_requested.connect(self._on_editor_read_requested)
        overlay.color_change_requested.connect(self._on_editor_color_change_requested)
        overlay.hotkey_requested.connect(self._on_editor_hotkey_requested)
        overlay.always_freeze_changed.connect(self._on_editor_always_freeze_changed)
        overlay.settings_requested.connect(self._on_editor_settings_requested)
        overlay.closed.connect(self._on_editor_closed)
        overlay.show()
        new_row, self._new_row_to_flash = self._new_row_to_flash, None
        if new_row is not None:
            overlay.flash_box(new_row, delay_ms=NEW_BOX_FLASH_DELAY_MS)

    def _on_editor_box_added(self, rect: QRect) -> None:
        logging.info("Editor: Add Area pressed, rect=%s", rect)
        name, self._next_read_area_number = self._free_name("Read Area", self._next_read_area_number)
        logging.info("Editor: creating ReadAreaRow '%s'", name)
        page = self._read_areas_editor.current_page if self._read_areas_editor is not None else 0
        row = self._add_read_area_row(name, page)
        logging.info("Editor: row created and table rebuilt, setting region")
        row.region = rect
        row.update_accessible_names(name)
        self._on_settings_requested(row)
        logging.info("Editor: registering new box back with the overlay")
        if self._read_areas_editor is not None:
            self._read_areas_editor.register_new_box(row, name, rect, row.box_color)
        logging.info("Editor: Add Area handling complete")

    def _on_editor_box_changed(self, key: object, rect: QRect) -> None:
        logging.info("_on_editor_box_changed: updating row.region to %s", rect)
        row: ReadAreaRow = key
        row.region = rect
        row.update_accessible_names(row.name_edit.text())
        if self._active_row is row:
            self._refresh_reads(row)
        logging.info("_on_editor_box_changed: done")

    def _on_editor_box_deleted(self, key: object) -> None:
        logging.info("_on_editor_box_deleted: removing a row")
        row: ReadAreaRow = key
        if row not in self._rows:
            return
        if self._active_row is row:
            self._close_panel()
        # Kept, so Undo in the editor can make the area again with all its settings.
        self._deleted_snapshots[key] = self._snapshot_of(row)
        self._remove_row(row)
        logging.info("_on_editor_box_deleted: done")

    def _restore_deleted_area(self, old_key: object) -> object | None:
        """Undo in the editor: the deleted area is made again, with its settings and hotkey. Returns its new key."""
        snapshot = self._deleted_snapshots.pop(old_key, None)
        if snapshot is None:
            return None
        row = self.add_area_from_snapshot(snapshot)
        if snapshot.hotkey:
            row.apply_saved_hotkey(snapshot.hotkey)
        self.areas_changed.emit()
        return row

    def _editor_name_check(self, key: object, new_name: str) -> bool:
        if self._name_taken(new_name, key):
            self._tell_name_taken(new_name)
            return False
        return True

    def _on_editor_name_change_requested(self, key: object, new_name: str) -> None:
        row: ReadAreaRow = key
        row.name_edit.setText(new_name)
        row.update_accessible_names(new_name)
        if self._active_row is row:
            self._panel_title.setText(new_name)

    def _on_row_read_finished(self, row: AreaRowBase, result: ReadResult) -> None:
        if result.only_already_read:
            return  # Nothing new was said, so nothing new for the history.
        voice = row.voice_combo.currentData() if row.voice_combo.isEnabled() else None
        self.scan_finished.emit(
            row.name_edit.text(),
            result.text,
            voice,
            row.speed,
            result.replaced_spans,
            result.original_text,
            result.translation_label,
            self._tab_name_of(row),
        )

    def _tab_name_of(self, row: AreaRowBase) -> str:
        """The tab a Read Area is on (the editor's tabs); empty for the other kinds of area."""
        page = getattr(row, "page", None)
        if not isinstance(row, ReadAreaRow) or page is None or not 0 <= page < len(self._pages):
            return ""
        return self._pages[page]

    def _on_editor_color_change_requested(self, key: object, hex_color: str) -> None:
        row: ReadAreaRow = key
        row.box_color = hex_color
        if self._active_row is row:
            self._refresh_reads(row)

    def _on_editor_read_requested(self, key: object, image) -> None:
        row: ReadAreaRow = key
        row.read_from_image(image)

    def _on_editor_always_freeze_changed(self, checked: bool) -> None:
        self._freeze_editor_by_default = checked

    def _on_editor_hotkey_requested(self, key: object) -> None:
        row: ReadAreaRow = key
        # Parented to the editor overlay (still open at this point), not the
        # row's own window (the main window, currently hidden behind that
        # same topmost overlay) - otherwise the capture dialog would render
        # behind the overlay instead of on top of it.
        row.start_hotkey_capture(dialog_parent=self._read_areas_editor)

    def _on_editor_settings_requested(self, key: object) -> None:
        row: ReadAreaRow = key
        if self._read_areas_editor is not None:
            # Closes first so the main window (currently hidden behind the
            # topmost overlay) is actually visible again once its Settings
            # panel opens - closeEvent's "closed" signal runs _on_editor_closed()
            # synchronously here, before this method continues.
            self._read_areas_editor.close()
        self.window().activateWindow()
        self.window().raise_()
        self._on_settings_requested(row)

    def _physical_row_of(self, row: AreaRowBase) -> int:
        """Where a row currently sits in the physical table: its place in the list and the headings above it.
        Computed rather than tracked, so it is always consistent with the groups."""
        return self._rows.index(row) + sum(1 for group in self._divider_groups() if group <= row.group)

    def _remove_row(self, row: AreaRowBase) -> None:
        """Removes one row with QTableWidget.removeRow(), which shifts every later row up on its own. No surviving
        row's widgets are ever detached and reattached: QTableWidget.removeCellWidget() schedules the widget for
        deletion, so a "detach, then put it back" rebuild leaves the table pointing at widgets Qt destroys a moment
        later (a hard crash, not a Python exception)."""
        present = self._divider_groups()
        physical_row = self._physical_row_of(row)
        row.remove()
        self._rows.remove(row)
        self.table.removeRow(physical_row)
        QTimer.singleShot(0, self._fit_list_width)
        # A group that is now empty loses its heading, and so do all of them when one group is left.
        for gone in sorted(set(present) - set(self._divider_groups()), reverse=True):
            self.table.removeRow(self._divider_position(gone, present))
            present.remove(gone)
        self.areas_changed.emit()

    def refresh_voices(self) -> None:
        """Every area's voice dropdown shows My Voices again."""
        for row in self._rows:
            row.refresh_voices()
        if self._active_row is not None:
            self._filling = True
            self._fill_detail_voice(self._active_row)
            self._filling = False

    def area_names(self) -> list[str]:
        """Every area's name, Quick Read Areas first, in table order."""
        return [row.name_edit.text() for row in self._rows]

    def row_by_name(self, name: str) -> AreaRowBase | None:
        return next((row for row in self._rows if row.name_edit.text() == name), None)

    def _watch_name(self, row: AreaRowBase) -> None:
        names = {"current": row.name_edit.text(), "good": row.name_edit.text()}

        def on_editing_finished() -> None:
            text = row.name_edit.text()
            if self._name_taken(text, row):
                # No two areas share a name: back to the one it had.
                row.name_edit.setText(names["good"])
                QTimer.singleShot(0, lambda: self._tell_name_taken(text))
            elif text.strip():
                names["good"] = text
            else:
                row.name_edit.setText(names["good"])
            row.name_edit.setReadOnly(True)
            self._panel_title_edit.hide()
            self._panel_title.show()

        row.name_edit.editingFinished.connect(on_editing_finished)
        # Only a rename (double-click, right-click or F2 on the name) makes it editable.
        row.name_edit.setReadOnly(True)

        def on_name_changed(new_name: str) -> None:
            if self._active_row is row:
                self._panel_title.setText(new_name)
            old_name, names["current"] = names["current"], new_name
            # Mid-typing, the old name can be another area's real name
            # (typing "Read Area 2" on the way to "Read Area 23"): what
            # reads that other area must stay with it.
            if all(other.name_edit.text() != old_name for other in self._rows if other is not row):
                self.area_renamed.emit(old_name, new_name)
            self.areas_changed.emit()

        row.name_edit.textChanged.connect(on_name_changed)
        self.areas_changed.emit()

    def _on_editor_closed(self) -> None:
        # Kept until the next editor closes, so it is not deleted while the click or key that closed it is still
        # being handled (that crashed the program).
        if self._read_areas_editor is not None:
            self._editor_page = self._read_areas_editor.current_page
        self._closed_editor, self._read_areas_editor = self._read_areas_editor, None
        self.hotkey_service.resume_all()
        self._edit_read_areas_button.setFocus(Qt.FocusReason.OtherFocusReason)

    def _build_settings_panel(self) -> QWidget:
        # Like on the Automations tab: the rounded white panel is inside a scroll area, so the scroll bar is at the
        # edge of the page, outside the panel.
        holder = QWidget(self)
        outer = QVBoxLayout(holder)
        outer.setContentsMargins(0, 0, 0, 0)
        # Shown while no area is picked.
        self._placeholder = QLabel("Pick an area in the list to see and change everything about it.", holder)
        self._placeholder.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._placeholder.setWordWrap(True)
        self._placeholder.setStyleSheet("color: #555555; border: none;")
        outer.addWidget(self._placeholder)
        scroll = QScrollArea(holder)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.hide()
        self._details_scroll = scroll
        outer.addWidget(scroll)
        panel = QFrame()
        panel.setObjectName("readAreaDetails")
        panel.setFrameShape(QFrame.Shape.NoFrame)
        panel.setStyleSheet("#readAreaDetails { background-color: white; border: 1px solid #b9c7d6; border-radius: 6px; }")
        scroll.setWidget(panel)

        layout = QVBoxLayout(panel)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(8)
        layout.setAlignment(Qt.AlignmentFlag.AlignTop)

        header_row = QHBoxLayout()
        self._panel_title = QLabel("", panel)
        self._panel_title.setStyleSheet("font-size: 16px; font-weight: bold; border: none;")
        header_row.addWidget(self._panel_title)
        self._panel_title_edit = QLineEdit(panel)
        self._panel_title_edit.setStyleSheet("font-size: 16px; font-weight: bold;")
        self._panel_title_edit.setAccessibleName("Area name")
        self._panel_title_edit.editingFinished.connect(self._finish_panel_rename)
        self._panel_title_edit.hide()
        header_row.addWidget(self._panel_title_edit)
        self._panel_title.installEventFilter(self)
        self._kind_label = QLabel("", panel)
        self._kind_label.setStyleSheet("color: #1a4f8b; background: #e3eef9; border-radius: 8px; padding: 1px 8px; font-size: 11px;")
        header_row.addWidget(self._kind_label)
        header_row.addStretch()
        # Upper right: the same rename as a double-click or right-click on the name.
        self._rename_button = QPushButton("Rename", panel)
        self._rename_button.setAccessibleDescription("Type a new name for this area")
        self._rename_button.clicked.connect(self._on_rename_button_clicked)
        header_row.addWidget(self._rename_button)
        layout.addLayout(header_row)

        # The groups of the panel, top to bottom. "When the hotkey is pressed" is for Quick Read Areas only (their
        # hotkey opens a picker); the sketch is for Read Areas, and the source for areas that read text.
        groups = QVBoxLayout()
        groups.setSpacing(8)

        # What the area reads: where its box is (Read Area), what the hotkey does (Quick Read Area), or the text
        # source (an area that reads text).
        self._reads_group, reads = self._panel_group("What it reads", panel)
        self._kind_note = QLabel(self._reads_group)
        self._kind_note.setWordWrap(True)
        self._kind_note.setStyleSheet("color: #555555; border: none;")
        reads.addWidget(self._kind_note)
        self._sketch = ScreenSketch(self._reads_group)
        reads.addWidget(self._sketch)
        self._sketch.clicked.connect(self._on_edit_read_areas_clicked)
        self._only_with_areas_checkbox = QCheckBox("Show only screens with areas", self._reads_group)
        self._only_with_areas_checkbox.setAccessibleDescription(
            "Leave out the screens that have no Read Area box on them"
        )
        self._only_with_areas_checkbox.setChecked(True)
        self._only_with_areas_checkbox.toggled.connect(self._sketch.set_only_with_areas)
        self._outside_note = QLabel(
            "Part of this box is outside every screen. The monitor may be gone, or the screens moved.", self._reads_group
        )
        self._outside_note.setWordWrap(True)
        self._outside_note.setStyleSheet("color: #7a5c00; font-weight: bold; border: none;")
        reads.addWidget(self._outside_note)
        self._outside_buttons = QWidget(self._reads_group)
        outside_row = QHBoxLayout(self._outside_buttons)
        outside_row.setContentsMargins(0, 0, 0, 0)
        move_in = QPushButton("Move It Into the Screen", self._outside_buttons)
        move_in.setAccessibleDescription("Move this box so it is on the screen again")
        move_in.clicked.connect(self._on_move_into_screen)
        outside_row.addWidget(move_in)
        ignore = QPushButton("Ignore", self._outside_buttons)
        ignore.setAccessibleDescription("Keep the box where it is and stop showing this warning")
        ignore.clicked.connect(self._on_ignore_outside)
        outside_row.addWidget(ignore)
        outside_row.addStretch()
        reads.addWidget(self._outside_buttons)
        self._edit_box_button = QPushButton("Open Area Editor...", self._reads_group)
        self._edit_box_button.setAccessibleDescription("Open the Read Area Editor to move or resize this box")
        self._edit_box_button.clicked.connect(self._on_edit_read_areas_clicked)
        editor_row = QHBoxLayout()
        editor_row.addWidget(self._edit_box_button)
        editor_row.addStretch()
        editor_row.addWidget(self._only_with_areas_checkbox)
        reads.addLayout(editor_row)
        groups.addWidget(self._reads_group)

        self._voice_group, voice = self._panel_group("Voice and Speed", panel)
        voice_row = QHBoxLayout()
        self._detail_voice = VoiceComboBox(self._voice_group)
        self._detail_voice.setAccessibleName("Voice")
        self._detail_voice.setMinimumContentsLength(18)
        self._detail_voice.currentIndexChanged.connect(self._on_detail_voice_changed)
        voice_row.addWidget(self._detail_voice, 1)
        self._detail_speed = QSpinBox(self._voice_group)
        self._detail_speed.setRange(SPEED_MIN, SPEED_MAX)
        self._detail_speed.setSingleStep(10)
        self._detail_speed.setValue(SPEED_DEFAULT)
        self._detail_speed.setSuffix("%")
        self._detail_speed.setAccessibleName("Read speed")
        self._detail_speed.setAccessibleDescription("Percent of the voice's normal speed, 100 is normal")
        self._detail_speed.valueChanged.connect(self._on_detail_speed_changed)
        speed_label = QLabel("Speed:", self._voice_group)
        speed_label.setStyleSheet("border: none;")
        voice_row.addWidget(speed_label)
        voice_row.addWidget(self._detail_speed)
        voice.addLayout(voice_row)
        read_now_row = QHBoxLayout()
        self._read_now_button = QPushButton("Manual Trigger", self._voice_group)
        self._read_now_button.setAccessibleDescription("Read this area now, as if its hotkey was pressed")
        self._read_now_button.clicked.connect(self._on_read_now_clicked)
        read_now_row.addWidget(self._read_now_button)
        read_now_row.addStretch()
        voice.addLayout(read_now_row)
        groups.addWidget(self._voice_group)

        self._picking_group, picking = self._panel_group("When the hotkey is pressed", panel)
        self._freeze_checkbox = QCheckBox("Freeze Screen", self._picking_group)
        self._freeze_checkbox.setAccessibleDescription("Freeze the screen capture while this area is active")
        self._freeze_checkbox.toggled.connect(self._on_freeze_changed)
        picking.addWidget(self._freeze_checkbox)
        self._minimize_checkbox = QCheckBox("Minimize GameTextReader Before Capturing", self._picking_group)
        self._minimize_checkbox.setAccessibleDescription(
            "Minimize GameTextReader's own window before opening the area picker"
        )
        self._minimize_checkbox.toggled.connect(self._on_minimize_changed)
        picking.addWidget(self._minimize_checkbox)
        groups.addWidget(self._picking_group, 1)

        # Image processing, the OCR engine and what happens to text that is still being spoken, in one group.
        reading_group, reading = self._panel_group("Reading Settings", panel)
        self._image_options = QWidget(reading_group)
        image_row = QHBoxLayout(self._image_options)
        image_row.setContentsMargins(0, 0, 0, 0)
        self._preprocess_checkbox = QCheckBox("Enable Image Processing", self._image_options)
        self._preprocess_checkbox.setAccessibleDescription("Apply image preprocessing before OCR for this area")
        self._preprocess_checkbox.toggled.connect(self._on_preprocess_enabled_changed)
        image_row.addWidget(self._preprocess_checkbox)
        self._image_processing_button = QPushButton("Image Processing...", self._image_options)
        self._image_processing_button.setAccessibleDescription("Configure image preprocessing for this area")
        self._image_processing_button.clicked.connect(self._on_image_processing_clicked)
        image_row.addWidget(self._image_processing_button)
        image_row.addStretch()
        reading.addWidget(self._image_options)
        # Quick Read Areas only, like Freeze Screen. Not tied to the Freeze
        # Screen checkbox: Space freezes the screen in the picker either way.
        self._process_freeze_checkbox = QCheckBox("Use Image Processing on the Freeze Screen", reading_group)
        self._process_freeze_checkbox.setAccessibleDescription(
            "The frozen screen shows this area's image processing, so you can see what will be read"
        )
        self._process_freeze_checkbox.toggled.connect(self._on_process_freeze_changed)
        reading.addWidget(self._process_freeze_checkbox)
        self._queue_next_scan_checkbox = QCheckBox("Queue Scanned Text if Still Speaking", reading_group)
        self._queue_next_scan_checkbox.setAccessibleDescription(
            "If speech is still playing when this area reads again, the new text waits its turn instead of interrupting it"
        )
        self._queue_next_scan_checkbox.toggled.connect(self._on_queue_next_scan_changed)
        reading.addWidget(self._queue_next_scan_checkbox)
        # For an area that reads text instead of a picture: from the selected text, or from the clipboard (both when the
        # hotkey is pressed, with this area's voice and speed). Shown instead of the OCR engine.
        self._text_source_row = QWidget(reading_group)
        text_source_layout = QHBoxLayout(self._text_source_row)
        text_source_layout.setContentsMargins(0, 0, 0, 0)
        source_label = QLabel("Reads:", self._text_source_row)
        source_label.setStyleSheet("border: none;")
        text_source_layout.addWidget(source_label)
        self._text_source_combo = QComboBox(self._text_source_row)
        self._text_source_combo.setAccessibleName("What this area reads")
        self._text_source_combo.setAccessibleDescription(
            "The text selected in the program in front (the hotkey copies it), or what is on the clipboard "
            "(both are read when the hotkey is pressed)"
        )
        self._text_source_combo.addItem("Selected Text", selected_text_service.SELECTED_TEXT)
        self._text_source_combo.addItem("Clipboard", CLIPBOARD_SOURCE)
        self._text_source_combo.currentIndexChanged.connect(self._on_text_source_changed)
        text_source_layout.addWidget(self._text_source_combo, 1)
        reads.addWidget(self._text_source_row)
        self._text_source_row.hide()
        # What the chosen source does.
        self._text_source_note = QLabel(self._reads_group)
        self._text_source_note.setWordWrap(True)
        self._text_source_note.setStyleSheet("color: #555555; border: none;")
        self._text_source_note.hide()
        reads.addWidget(self._text_source_note)
        # Which OCR engine this area reads with: the one for every area (in Settings), or its own.
        engine_row = QHBoxLayout()
        self._engine_label = QLabel("OCR Engine:", reading_group)
        self._engine_label.setStyleSheet("border: none;")
        engine_row.addWidget(self._engine_label)
        self._area_engine_combo = QComboBox(reading_group)
        self._area_engine_combo.setAccessibleName("OCR Engine for this area")
        self._area_engine_combo.setAccessibleDescription(
            "The OCR engine this area reads with. Default uses the default OCR engine, set in the Add-ons tab"
        )
        self._area_engine_combo.setMinimumContentsLength(14)
        self._area_engine_combo.currentIndexChanged.connect(self._on_area_engine_changed)
        engine_row.addWidget(self._area_engine_combo, 1)
        reading.addLayout(engine_row)
        # For an engine that sends the picture away: what that means (Settings says it for the one in Settings).
        self._area_engine_note = QLabel(reading_group)
        self._area_engine_note.setWordWrap(True)
        self._area_engine_note.setStyleSheet(WARNING_TEXT_STYLE + " border: none;")
        self._area_engine_note.hide()
        reading.addWidget(self._area_engine_note)
        groups.addWidget(reading_group, 1)

        self._translation_group, translating = self._panel_group("Translation", panel)
        self._detail_translate = QCheckBox("Translate the text that is found in this area", self._translation_group)
        self._detail_translate.toggled.connect(self._on_detail_translate_changed)
        translating.addWidget(self._detail_translate)
        # While Always Translate is on in Settings the box is ticked and greyed out; clicking it says why.
        self._translate_cover = LockedClickCover(self._detail_translate, self._tell_translate_is_locked)
        self._translate_from_combo = self._area_language_combo("Translate From", self._translation_group)
        self._translate_from_combo.currentIndexChanged.connect(self._on_translate_from_changed)
        self._translate_to_combo = self._area_language_combo("Translate To", self._translation_group)
        self._translate_to_combo.currentIndexChanged.connect(self._on_translate_to_changed)
        language_row = QHBoxLayout()
        for text, combo in (("From:", self._translate_from_combo), ("To:", self._translate_to_combo)):
            label = QLabel(text, self._translation_group)
            label.setStyleSheet("border: none;")
            language_row.addWidget(label)
            language_row.addWidget(combo, 1)
        translating.addLayout(language_row)
        # For the AI translators: what this area's text is (empty: the one in the translator's settings).
        self._hint_widget = QWidget(self._translation_group)
        hint_row = QHBoxLayout(self._hint_widget)
        hint_row.setContentsMargins(0, 0, 0, 0)
        hint_label = QLabel("What is this text?", self._hint_widget)
        hint_label.setStyleSheet("border: none;")
        hint_row.addWidget(hint_label)
        self._hint_edit = QLineEdit(self._hint_widget)
        self._hint_edit.setAccessibleName("What is this text")
        self._hint_edit.setAccessibleDescription(
            "Optional. Tells the AI translator what this area shows, for example a game menu. Empty uses the one in the translator's settings"
        )
        self._hint_edit.setPlaceholderText("same as in the add-on")
        self._hint_edit.editingFinished.connect(self._on_hint_changed)
        hint_row.addWidget(self._hint_edit, 1)
        translating.addWidget(self._hint_widget)
        groups.addWidget(self._translation_group, 1)

        layout.addLayout(groups)

        delete_row = QHBoxLayout()
        delete_button = QPushButton("Delete This Area", panel)
        delete_button.setStyleSheet(DANGER_BUTTON_STYLE)
        delete_button.setAccessibleDescription("Delete this area")
        delete_button.clicked.connect(self._on_delete_active_clicked)
        delete_row.addWidget(delete_button)
        delete_row.addStretch()
        layout.addLayout(delete_row)
        layout.addStretch(1)  # Spare room goes under everything, not between the groups.

        self._settings_panel = holder
        return holder

    def _area_language_combo(self, name: str, parent: QWidget) -> QComboBox:
        combo = QComboBox(parent)
        combo.setAccessibleName(name)
        combo.setMinimumContentsLength(12)
        combo.addItem(SAME_LANGUAGE_TEXT, "")
        return combo

    @staticmethod
    def _fill_area_languages(combo: QComboBox, available: list[tuple[str, str]], wanted: str) -> None:
        """The languages that can be used now. One chosen before that has since been deleted
        stays in the list, marked, so the choice isn't lost."""
        combo.blockSignals(True)
        combo.clear()
        combo.addItem(SAME_LANGUAGE_TEXT, "")
        for code, language in available:
            combo.addItem(language, code)
        if wanted and combo.findData(wanted) < 0:
            combo.addItem(f"{translation_service.language_name(wanted)} (not downloaded)", wanted)
        combo.setCurrentIndex(max(combo.findData(wanted), 0))
        combo.blockSignals(False)

    def _panel_group(self, title: str, parent: QWidget) -> tuple[QWidget, QVBoxLayout]:
        """A settings panel group: a bold title with a black line to its
        right, and a column under it for the group's controls."""
        group = QWidget(parent)
        # As tall as its controls need; spare room stays under the last group.
        group.setSizePolicy(QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Maximum)
        column = QVBoxLayout(group)
        column.setContentsMargins(0, 0, 0, 0)
        column.setSpacing(4)
        header = QHBoxLayout()
        header.setSpacing(8)
        label = QLabel(title, group)
        label.setStyleSheet("font-weight: bold; color: #000000; border: none;")
        header.addWidget(label)
        line = QFrame(group)
        # Drawn as a top border rather than an HLine: the panel's own
        # QFrame style would otherwise restyle it.
        line.setFixedHeight(1)
        line.setStyleSheet("QFrame { border: none; border-top: 1px solid #000000; background: transparent; }")
        header.addWidget(line, 1, Qt.AlignmentFlag.AlignVCenter)
        column.addLayout(header)
        controls = QVBoxLayout()
        controls.setSpacing(3)
        column.addLayout(controls)
        column.addStretch()
        return group, controls

    def _on_settings_requested(self, row: AreaRowBase) -> None:
        self._active_row = row
        self._placeholder.hide()
        self._details_scroll.show()
        self._mark_active_row(row)
        self._panel_title.setText(row.name_edit.text())
        is_quick_read = isinstance(row, AutoReadAreaRow)

        if is_quick_read:
            self._freeze_checkbox.blockSignals(True)
            self._freeze_checkbox.setChecked(row.freeze_screen)
            self._freeze_checkbox.blockSignals(False)

        if is_quick_read:
            self._process_freeze_checkbox.blockSignals(True)
            self._process_freeze_checkbox.setChecked(row.process_freeze_screen)
            self._process_freeze_checkbox.blockSignals(False)

        if is_quick_read:
            self._minimize_checkbox.blockSignals(True)
            self._minimize_checkbox.setChecked(row.minimize_before_capture)
            self._minimize_checkbox.blockSignals(False)

        self._queue_next_scan_checkbox.blockSignals(True)
        self._queue_next_scan_checkbox.setChecked(row.queue_next_scan)
        self._queue_next_scan_checkbox.blockSignals(False)
        self._fill_area_engines(row)
        # An area that reads text (selected text or the clipboard) shows what it reads instead of the OCR engine and
        # the picture settings.
        text_area = self._is_text_area(row)
        self._filling = True
        self._text_source_combo.setCurrentIndex(max(self._text_source_combo.findData(CLIPBOARD_SOURCE if row.read_clipboard else selected_text_service.SELECTED_TEXT), 0))
        self._filling = False
        self._text_source_row.setVisible(text_area)
        self._engine_label.setVisible(not text_area)
        self._area_engine_combo.setVisible(not text_area)
        self._image_options.setVisible(not text_area)
        self._process_freeze_checkbox.setVisible(is_quick_read and not text_area)
        self._text_source_note.setVisible(text_area)
        self._text_source_note.setText(self._text_source_text(row.read_clipboard))

        self._preprocess_checkbox.blockSignals(True)
        self._preprocess_checkbox.setChecked(row.preprocess_enabled)
        self._preprocess_checkbox.blockSignals(False)

        # Only there while translation is enabled (the Translate box in the table turns it on for the area).
        self._translation_group.setVisible(self._translation_enabled())
        self._fill_area_languages(self._translate_from_combo, translation_service.available_sources(), row.translate_from)
        self._fill_area_languages(self._translate_to_combo, translation_service.available_targets(), row.translate_to)
        self._hint_widget.setVisible(translation_service.is_ai())
        self._hint_edit.setText(row.translate_hint)

        self._picking_group.setVisible(is_quick_read and not text_area)
        # A Quick Read Area picks its spot with its hotkey each time, so there is nothing to trigger by hand.
        self._read_now_button.setVisible(not (is_quick_read and not text_area))

        self._refresh_details(row)

    def _close_panel(self) -> None:
        """No area is picked: the details say so."""
        self._active_row = None
        self._mark_active_row(None)
        self._details_scroll.hide()
        self._placeholder.show()

    def _mark_active_row(self, row: AreaRowBase | None) -> None:
        """The picked area's tile in the list has a blue border."""
        for other in self._rows:
            self._style_tile(other, other is row)

    @staticmethod
    def _style_tile(row: AreaRowBase, picked: bool) -> None:
        """The border of a tile: grey, or blue and thicker while the area is picked. While the area is reading (and its voice is
        speaking) the tile looks pressed in: darker, with an edge all around."""
        row.tile_picked = picked
        border = "2px solid #1a5fb4" if picked else "1px solid #b9c7d6"
        background = "#eef4fb" if picked else "#ffffff"
        tile = row.name_edit.parentWidget()
        if tile is None:
            return
        pressed = ""
        if row.active:
            pressed = "border: 2px solid #6b7f99; background-color: #cfdae8;"
        tile.setStyleSheet(f"#tile {{ background-color: {background}; border: {border}; margin: 4px 0px; border-radius: 6px; {pressed} }}")

    def _kind_text(self, row: AreaRowBase) -> str:
        if self._is_text_area(row):
            return "Clipboard / Selected Text"
        return "Quick Read Area" if isinstance(row, AutoReadAreaRow) else "Read Area"

    def _refresh_details(self, row: AreaRowBase) -> None:
        """Fills the details that are not the old settings: the kind, where the box is, the hotkey, voice and speed."""
        self._filling = True
        try:
            self._kind_label.setText(self._kind_text(row))
            self._refresh_reads(row)
            self._fill_detail_voice(row)
            self._detail_speed.setValue(row.speed)
            self._apply_always_translate()
        finally:
            self._filling = False

    @staticmethod
    def _text_source_text(clipboard: bool) -> str:
        """What an area that reads text does, for the chosen source."""
        if clipboard:
            return "Reads what is on the clipboard now, each time the hotkey is pressed. Copy something first, then press the hotkey."
        return (
            "Reads the text you have selected in the program in front. The hotkey copies the selection and speaks it. "
            "No screen picture and no OCR."
        )

    def _refresh_reads(self, row: AreaRowBase) -> None:
        """What the area reads: the screens with the boxes on them (a Read Area), or what the hotkey does."""
        text_area = self._is_text_area(row)
        is_box = isinstance(row, ReadAreaRow)
        self._sketch.setVisible(is_box)
        self._only_with_areas_checkbox.setVisible(is_box)
        if is_box:
            others = [
                other.region for other in self._rows if other is not row and isinstance(other, ReadAreaRow) and other.region is not None
            ]
            self._sketch.show_box(row.region, row.name_edit.text(), row.box_color, others)
        outside = (
            is_box
            and row.region is not None
            and is_outside_screens(row.region)
            and not getattr(row, "ignore_outside", False)
        )
        self._outside_note.setVisible(outside)
        self._outside_buttons.setVisible(outside)
        self._edit_box_button.setVisible(is_box)
        quick = isinstance(row, AutoReadAreaRow) and not text_area
        self._kind_note.setVisible(quick or is_box)
        if quick:
            self._kind_note.setText(
                "Drag a box over the text you want read. The app finds the text in it with OCR and speaks it."
            )
        elif is_box:
            self._kind_note.setText(
                "Reads the text inside this box every time the hotkey is pressed."
                + (" This area has no box yet. Open the editor to draw one." if row.region is None else "")
            )

    def _fill_detail_voice(self, row: AreaRowBase) -> None:
        combo = self._detail_voice
        combo.blockSignals(True)
        if tts_service_module.AVAILABLE_ENGINES:
            combo.fill(self.tts_service.list_numbered_voices())
            combo.setEnabled(True)
        else:
            combo.clear()
            combo.addItem("No voice engine")
            combo.setEnabled(False)
        index = combo.findData(row.voice_combo.currentData()) if row.voice_combo.currentData() else -1
        combo.setCurrentIndex(max(index, 0) if combo.count() else -1)
        combo.blockSignals(False)

    def _on_detail_voice_changed(self, index: int) -> None:
        row = self._active_row
        if self._filling or row is None or index < 0:
            return
        target = row.voice_combo.findData(self._detail_voice.itemData(index))
        if target >= 0:
            row.forget_missing_voice()  # Picking the voice that is shown counts too, even when it is the one already in the list.
            row.voice_combo.setCurrentIndex(target)
            self.areas_changed.emit()

    def _on_detail_speed_changed(self, value: int) -> None:
        if not self._filling and self._active_row is not None:
            self._active_row.speed = value
            self.areas_changed.emit()

    def _apply_always_translate(self) -> None:
        """Always Translate is on in Settings: every area translates, so the box shows ticked and can't be changed.
        Off: the box shows the area's own choice again."""
        if not hasattr(self, "_detail_translate"):
            return
        locked = self.settings_page.always_translate
        row = self._active_row
        was_filling, self._filling = self._filling, True
        try:
            self._detail_translate.setChecked(True if locked else bool(row is not None and row.translate))
            self._detail_translate.setEnabled(not locked)
            self._detail_translate.setAccessibleDescription(
                "Always Translate is on in Settings, so every area is translated. Turn it off there to change this"
                if locked
                else ""
            )
        finally:
            self._filling = was_filling
        self._translate_cover.set_locked(locked)

    def refresh_always_translate(self) -> None:
        """Always Translate was changed in Settings (or its saved value was applied)."""
        self._apply_always_translate()

    def _tell_translate_is_locked(self) -> None:
        QMessageBox.information(
            self,
            "Always Translate Is On",
            f"{bold('Always Translate')} is turned on in Settings, so every area is translated.<br><br>"
            f"To change this option for an area, turn off {bold('Always Translate')} in Settings first.",
        )

    def _on_detail_translate_changed(self, checked: bool) -> None:
        if not self._filling and self._active_row is not None:
            self._active_row.translate = checked
            self.areas_changed.emit()
            if checked:
                self._warn_if_language_missing(self._active_row)

    def _warn_if_language_missing(self, row: AreaRowBase) -> None:
        """Translating is switched on for the area but one of its languages isn't downloaded: says so."""
        wanted = {
            "from": row.translate_from or translation_service.settings.from_code,
            "to": row.translate_to or translation_service.settings.to_code,
        }
        sources = {code for code, _ in translation_service.available_sources()}
        targets = {code for code, _ in translation_service.available_targets()}
        missing = [
            translation_service.language_name(code)
            for code, available in ((wanted["from"], sources), (wanted["to"], targets))
            if code and code not in available
        ]
        if not missing:
            return
        QMessageBox.information(
            self,
            "Language Not Downloaded",
            f"{' and '.join(dict.fromkeys(missing))} is not downloaded, so {row.name_edit.text()} can't translate yet.\n\n"
            "Download it in the Add-ons tab, or pick other languages here.",
        )

    def _on_read_now_clicked(self) -> None:
        if self._active_row is not None:
            self._active_row._on_hotkey_triggered()

    def _on_delete_active_clicked(self) -> None:
        row = self._active_row
        if row is None:
            return
        answer = QMessageBox.question(
            self,
            "Delete Area",
            f"Delete {row.name_edit.text()}?\n\nThis can't be undone.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        self._close_panel()
        self._remove_row(row)
        self._new_area_button.setFocus(Qt.FocusReason.OtherFocusReason)

    def _on_move_into_screen(self) -> None:
        row = self._active_row
        if row is None or row.region is None:
            return
        row.region = moved_into_screen(row.region)
        if self._read_areas_editor is not None:
            self._read_areas_editor.set_box_rect(row, row.region)
        self._refresh_reads(row)
        self.areas_changed.emit()
        self._edit_box_button.setFocus(Qt.FocusReason.OtherFocusReason)

    def _on_ignore_outside(self) -> None:
        row = self._active_row
        if row is None:
            return
        row.ignore_outside = True
        self._refresh_reads(row)
        self._edit_box_button.setFocus(Qt.FocusReason.OtherFocusReason)

    def _on_freeze_changed(self, checked: bool) -> None:
        if isinstance(self._active_row, AutoReadAreaRow):
            self._active_row.freeze_screen = checked

    def _on_process_freeze_changed(self, checked: bool) -> None:
        if isinstance(self._active_row, AutoReadAreaRow):
            self._active_row.process_freeze_screen = checked
            if checked:
                # It's about the frozen screen, so freezing comes with it.
                self._freeze_checkbox.setChecked(True)

    def _on_minimize_changed(self, checked: bool) -> None:
        if isinstance(self._active_row, AutoReadAreaRow):
            self._active_row.minimize_before_capture = checked

    def _on_queue_next_scan_changed(self, checked: bool) -> None:
        if self._active_row is not None:
            self._active_row.queue_next_scan = checked

    def _fill_area_engines(self, row: AreaRowBase) -> None:
        """The engines this area can read with: Same as Settings, then every engine that can be used now. One
        chosen before that can't be used any more stays in the list, marked, so the choice isn't lost."""
        combo = self._area_engine_combo
        combo.blockSignals(True)
        combo.clear()
        combo.addItem(SAME_ENGINE_TEXT, "")
        available = ocr_service.available_engines()
        for engine in available:
            combo.addItem(ocr_service.ENGINE_LABELS[engine], engine)
        if row.ocr_engine and row.ocr_engine != selected_text_service.SELECTED_TEXT and row.ocr_engine not in available:
            combo.addItem(f"{ocr_service.ENGINE_LABELS.get(row.ocr_engine, row.ocr_engine)} (not set up)", row.ocr_engine)
        combo.setCurrentIndex(max(combo.findData(row.ocr_engine), 0))
        combo.blockSignals(False)
        self._show_area_engine_note(row.ocr_engine)

    def _show_area_engine_note(self, engine: str) -> None:
        online = ocr_service.is_online(engine)
        self._area_engine_note.setVisible(online)
        if online:
            self._area_engine_note.setText(online_note_text(engine))

    def _on_area_engine_changed(self) -> None:
        if self._active_row is not None:
            self._active_row.ocr_engine = self._area_engine_combo.currentData() or ""
            self.areas_changed.emit()
            self._show_area_engine_note(self._active_row.ocr_engine)

    def _on_translate_from_changed(self) -> None:
        row = self._active_row
        if row is None:
            return
        code = self._translate_from_combo.currentData()
        # "" is the language chosen in the translator's settings.
        wanted = code or translation_service.settings.from_code
        if self.source_check is not None and row.translate and self._translation_enabled() and not self.source_check(wanted, row.ocr_engine):
            # Cancelled: the language it was.
            self._translate_from_combo.blockSignals(True)
            self._translate_from_combo.setCurrentIndex(max(self._translate_from_combo.findData(row.translate_from), 0))
            self._translate_from_combo.blockSignals(False)
            return
        row.translate_from = code

    def _on_hint_changed(self) -> None:
        if self._active_row is not None:
            self._active_row.translate_hint = self._hint_edit.text().strip()

    def _on_translate_to_changed(self) -> None:
        if self._active_row is not None:
            self._active_row.translate_to = self._translate_to_combo.currentData()

    def _on_preprocess_enabled_changed(self, checked: bool) -> None:
        if self._active_row is not None:
            self._active_row.preprocess_enabled = checked

    def _on_image_processing_clicked(self) -> None:
        if self._active_row is None:
            return

        row = self._active_row
        dialog = ImageProcessingDialog(
            row.name_edit.text(),
            row.region,
            row.processing_settings,
            tts_service=row.tts_service,
            read_options=row.read_options(trial=True) if row.settings_page.ocr_engine is not None else None,
            parent=self,
        )
        if dialog.exec() == QDialog.DialogCode.Accepted:
            row.processing_settings = dialog.result_settings()
            row.preprocess_enabled = True
            self._preprocess_checkbox.blockSignals(True)
            self._preprocess_checkbox.setChecked(True)
            self._preprocess_checkbox.blockSignals(False)

    def _is_name_edit(self, widget: object) -> bool:
        return any(row.name_edit is widget for row in self._rows)

    def _is_rename_gesture(self, watched: object, event) -> bool:
        """Double-click or right-click on a name (in its tile or above the details), or F2 on a tile's name."""
        if watched is not self._panel_title and not self._is_name_edit(watched):
            return False
        kind = event.type()
        if kind == QEvent.Type.MouseButtonDblClick:
            return True
        if kind == QEvent.Type.MouseButtonPress:
            return event.button() == Qt.MouseButton.RightButton
        return kind == QEvent.Type.KeyPress and event.key() == Qt.Key.Key_F2 and watched is not self._panel_title

    def _tile_row_at(self, widget: QWidget) -> AreaRowBase | None:
        """The area whose tile (either half of it) the widget is part of."""
        for row in self._rows:
            for holder in (row.name_edit.parentWidget(), row.hotkey_button.parentWidget()):
                if holder is not None and (widget is holder or holder.isAncestorOf(widget)):
                    return row
        return None

    def _begin_rename(self, row: AreaRowBase, in_panel: bool) -> None:
        """The name of the area can be typed over, either in its tile or above the details."""
        if in_panel:
            self._panel_title.hide()
            self._panel_title_edit.setText(row.name_edit.text())
            self._panel_title_edit.show()
            self._panel_title_edit.setFocus(Qt.FocusReason.OtherFocusReason)
            self._panel_title_edit.selectAll()
            return
        row.name_edit.setReadOnly(False)
        row.name_edit.setFocus(Qt.FocusReason.OtherFocusReason)
        row.name_edit.selectAll()

    def _on_rename_button_clicked(self) -> None:
        if self._active_row is not None:
            self._begin_rename(self._active_row, True)

    def _finish_panel_rename(self) -> None:
        """The name typed above the details is the area's name."""
        row = self._active_row
        if row is None or not self._panel_title_edit.isVisible():
            return
        row.name_edit.setText(self._panel_title_edit.text())
        row.name_edit.editingFinished.emit()

    def _on_mouse_pressed(self, event) -> None:
        """A click anywhere on a tile picks its area. A click on the empty space of the list or the page (not on a
        button, and not in the details) picks none."""
        # The widget under the cursor, not the one the event is delivered to: a press a tile does not use is passed on
        # to the list behind it, and that must not count as a click on empty space.
        widget = QApplication.widgetAt(event.globalPosition().toPoint())
        if widget is None or not self.isVisible():
            return
        # A press a widget doesn't use is passed on to its parent, so the same press arrives more than once.
        press = (event.timestamp(), event.globalPosition().toPoint())
        if press == self._last_press and press[0] != 0:
            return
        self._last_press = press
        if self._in_delete_mode():
            # Picking areas to delete: a click anywhere on a tile ticks or unticks its box (the box itself works
            # as it always did).
            row = self._tile_row_at(widget)
            if row is not None and widget is not row.delete_checkbox:
                row.delete_checkbox.toggle()
            return
        if widget is not self and not self.isAncestorOf(widget):
            return
        row = self._tile_row_at(widget)
        if row is not None:
            if row is not self._active_row:
                self._on_settings_requested(row)
            return
        # A click anywhere else leaves the picked area picked (like on the Automations tab).

    def hideEvent(self, event) -> None:
        super().hideEvent(event)
        QApplication.instance().removeEventFilter(self)

    def showEvent(self, event) -> None:
        super().showEvent(event)
        QApplication.instance().installEventFilter(self)
        # Coming to this tab with no area picked: the first one is picked, so the panel is not empty. The keyboard
        # is not moved.
        if self._active_row is None and self._rows and not self._in_delete_mode():
            self._on_settings_requested(self._rows[0])

    # -- deleting areas -------------------------------------------------

    def _in_delete_mode(self) -> bool:
        return self._delete_mode

    def _ticked_for_delete(self) -> list[AreaRowBase]:
        return [row for row in self._rows if row.delete_checkbox.isChecked()]

    def _on_delete_areas_clicked(self) -> None:
        if not self._in_delete_mode():
            self._close_panel()
            self._delete_mode = True
            for row in self._rows:
                row.delete_checkbox.show()
            self._cancel_delete_button.show()
            self._grey_out_for_delete(True)
            self._update_delete_button()
            if self._rows:
                self._rows[0].delete_checkbox.setFocus(Qt.FocusReason.OtherFocusReason)
            return

        doomed = self._ticked_for_delete()
        if not doomed:
            return
        count = len(doomed)
        names = "\n".join(f"  {row.name_edit.text()}" for row in doomed)
        which = "this area" if count == 1 else f"these {count} areas"
        answer = QMessageBox.question(
            self,
            "Delete Areas",
            f"Delete {which}?\n{names}\n\nThis can't be undone.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        if self._active_row in doomed:
            self._close_panel()
        for row in doomed:
            self._remove_row(row)
        self._exit_delete_mode()

    def _on_delete_ticked(self, row: AreaRowBase, ticked: bool) -> None:
        strike_tile(row.name_edit.parentWidget(), ticked)  # Ticked: a line goes through its name.
        self._update_delete_button()

    def _grey_out_for_delete(self, on: bool) -> None:
        """While areas are being picked to delete, only the Delete boxes (and the buttons for deleting) work: the
        rest is greyed out. The space each field sits in is greyed, not the field itself, so a field that is off for
        its own reasons (no speech engine) stays off."""
        for button in (self._new_area_button, self._edit_read_areas_button):
            button.setEnabled(not on)
        for row in self._rows:
            tile = row.name_edit.parentWidget()
            # The tile itself stays enabled, so a click on it can tick the box; what is in it is greyed out and lets
            # the click through to the tile.
            for inside in tile.findChildren(QWidget):
                if inside is row.delete_checkbox:
                    continue
                inside.setEnabled(not on)
                inside.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, on)
            for widget in row.cell_widgets:
                if widget is not row.delete_checkbox and widget.parentWidget() is not tile:
                    widget.parentWidget().setEnabled(not on)

    def _update_delete_button(self) -> None:
        if not self._in_delete_mode():
            self._delete_areas_button.setText(DELETE_AREAS_LABEL)
            self._delete_areas_button.setStyleSheet("")
            self._delete_areas_button.setEnabled(True)
            return
        count = len(self._ticked_for_delete())
        # Red only once it really deletes.
        self._delete_areas_button.setStyleSheet(DANGER_BUTTON_STYLE)
        self._delete_areas_button.setText(f"Delete Selected ({count})")
        self._delete_areas_button.setEnabled(count > 0)

    def _exit_delete_mode(self) -> None:
        if not self._in_delete_mode():
            return
        for row in self._rows:
            row.delete_checkbox.setChecked(False)
        self._delete_mode = False
        for row in self._rows:
            row.delete_checkbox.hide()
        self._cancel_delete_button.hide()
        self._grey_out_for_delete(False)
        self._update_delete_button()
        self._delete_areas_button.setFocus(Qt.FocusReason.OtherFocusReason)

    def _last_column(self) -> int:
        """The right-most field Left/Right arrows can reach: the Delete
        checkbox only while picking areas to delete."""
        return DELETE_COL if self._in_delete_mode() else HOTKEY_COL

    def _visible_column(self, col: int, step: int) -> int:
        """The next column in that direction that is shown (the Translate column can be hidden)."""
        col += step
        while 0 < col < NUM_COLUMNS - 1 and self.table.isColumnHidden(col):
            col += step
        return min(max(col, 0), self._last_column())

    def _grid_position(self, widget: QWidget) -> tuple[int, int] | tuple[None, None]:
        for row_index, row in enumerate(self._rows):
            if widget in row.cell_widgets:
                return row_index, row.cell_widgets.index(widget)
        return None, None

    def _focus_cell(self, row_index: int, col_index: int) -> None:
        self._rows[row_index].cell_widgets[col_index].setFocus(Qt.FocusReason.OtherFocusReason)

    def eventFilter(self, watched, event) -> bool:
        if event.type() == QEvent.Type.FocusIn and not self._in_delete_mode():
            # Moving into an area's fields picks that area: its details show on the right.
            row_index, _column = self._grid_position(watched)
            if row_index is not None and self._rows[row_index] is not self._active_row:
                self._on_settings_requested(self._rows[row_index])
            return False
        if self._is_rename_gesture(watched, event):
            row = self._active_row if watched is self._panel_title else next(
                (other for other in self._rows if other.name_edit is watched), None
            )
            if row is not None:
                self._begin_rename(row, watched is self._panel_title)
            return True
        if event.type() == QEvent.Type.ContextMenu and (watched is self._panel_title or self._is_name_edit(watched)):
            return True
        if event.type() == QEvent.Type.MouseButtonPress:
            self._on_mouse_pressed(event)
            return False

        if event.type() != QEvent.Type.KeyPress:
            return super().eventFilter(watched, event)

        key = event.key()

        # Tab/Shift+Tab are treated exactly like Right/Left everywhere in this
        # page: plain Qt Tab order is unreliable across widgets built at
        # different times (see main_window.py) and, worse, would happily walk
        # straight into the settings panel while it's collapsed to zero width.
        # Routing Tab through the same explicit logic as the arrow keys means
        # keyboard focus only ever lands somewhere actually visible.
        forward = key in (Qt.Key.Key_Right, Qt.Key.Key_Tab)
        backward = key in (Qt.Key.Key_Left, Qt.Key.Key_Backtab)

        if watched is self._new_area_button:
            if forward:
                self._edit_read_areas_button.setFocus(Qt.FocusReason.OtherFocusReason)
                return True
            if key == Qt.Key.Key_Down:
                if self._rows:
                    self._focus_cell(0, NAME_COL)
                else:
                    self._edit_read_areas_button.setFocus(Qt.FocusReason.OtherFocusReason)
                return True
            return super().eventFilter(watched, event)

        if watched is self._edit_read_areas_button:
            if backward:
                self._new_area_button.setFocus(Qt.FocusReason.OtherFocusReason)
                return True
            if forward or key == Qt.Key.Key_Down:
                if self._rows:
                    self._focus_cell(0, NAME_COL)
                return True
            return super().eventFilter(watched, event)

        row_index, col_index = self._grid_position(watched)
        if row_index is None:
            return super().eventFilter(watched, event)

        # Arrow keys (and Tab) move through the area rows like a spreadsheet
        # grid: Left/Right across a row's fields (wrapping to the next/previous
        # area at the row's ends, or into that row's open settings panel from
        # its Settings button), Up/Down between areas in the same field. A
        # QLineEdit only gives up the plain Left/Right arrow once its cursor is
        # already at the start/end of the text, and a QComboBox only gives up
        # Up/Down while its popup is closed, so normal text editing and value
        # picking still work; Tab/Backtab always move regardless, since neither
        # widget treats those as text/value-editing keys. This flat _rows list
        # spans both area type groups, so Up/Down (and wrapping Left/Right)
        # cross straight over a divider row without needing to know it's there
        # - the divider isn't in this list at all.
        if backward:
            if key == Qt.Key.Key_Left and isinstance(watched, QLineEdit) and watched.cursorPosition() != 0:
                return super().eventFilter(watched, event)
            if col_index > 0:
                self._focus_cell(row_index, self._visible_column(col_index, -1))
            elif row_index > 0:
                self._focus_cell(row_index - 1, self._last_column())
            else:
                self._edit_read_areas_button.setFocus(Qt.FocusReason.OtherFocusReason)
            return True

        if forward:
            if key == Qt.Key.Key_Right and isinstance(watched, QLineEdit) and watched.cursorPosition() != len(watched.text()):
                return super().eventFilter(watched, event)
            if col_index < self._last_column():
                self._focus_cell(row_index, self._visible_column(col_index, 1))
            elif self._active_row is self._rows[row_index]:
                self._detail_voice.setFocus(Qt.FocusReason.OtherFocusReason)
            elif row_index < len(self._rows) - 1:
                self._focus_cell(row_index + 1, NAME_COL)
            return True

        if key == Qt.Key.Key_Up:
            if isinstance(watched, QComboBox) and watched.view().isVisible():
                return super().eventFilter(watched, event)
            if row_index > 0:
                self._focus_cell(row_index - 1, col_index)
            else:
                self._edit_read_areas_button.setFocus(Qt.FocusReason.OtherFocusReason)
            return True

        if key == Qt.Key.Key_Down:
            if isinstance(watched, QComboBox) and watched.view().isVisible():
                return super().eventFilter(watched, event)
            if row_index < len(self._rows) - 1:
                self._focus_cell(row_index + 1, col_index)
            return True

        return super().eventFilter(watched, event)

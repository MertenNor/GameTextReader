"""Voice Manager: the voices of each engine as tiles (or a list), and My Voices, the list that shows up in every
voice dropdown. Each voice has buttons to hear it, to customize it and to add it to My Voices or take it out. Panels
slide in over the page to preview a voice, to download or remove engine voices and to make custom ones. The page only
shows and asks; the lists are kept by services/speech/voice_library_service.py.

Every installed voice has a number, fixed by its place among all the installed voices, so the same voice has the same
number everywhere."""
import logging
import re

from PySide6.QtCore import QItemSelectionModel, Qt, QTimer, Signal
from PySide6.QtGui import QAccessible, QAction, QAccessibleAnnouncementEvent, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QFrame,
    QHBoxLayout,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QMenu,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSizePolicy,
    QSplitter,
    QVBoxLayout,
    QWidget,
)

from services.automation import read_service
from services.speech import tts_service as tts_service_module
from services.speech.tts_service import TtsService
from services.speech.voice_library_service import voice_library
from services.speech import kokoro_service, online_voices, piper_service
from ui.widgets.popup_text import bold, bullets
from ui.widgets.play_icon import speaker_icon
from ui.voices.test_texts import QUICK_LISTEN_DEFAULT
from ui.constants import ADD_BUTTON_STYLE, ERROR_TEXT_STYLE, GREEN_BUTTON_STYLE, SECONDARY_TEXT_STYLE, UPDATE_COLOR
from ui.voices.custom_voices_panel import CustomVoicesPanel
from ui.voices.download_voices_panel import DownloadVoicesPanel
from ui.voices.preview_panel import PreviewPanel
from ui.widgets.rename import ask_new_name
from ui.voices.voice_browser import ALL_GROUP, VoiceBrowser, VoiceEntry
from ui.voices.voice_columns import (
    CUSTOM,
    KOKORO,
    PIPER,
    WINDOWS,
    KIND_NAMES,
    MISSING_ROLE,
    ColumnsDelegate,
    VoiceComboBox,
    full_text,
    group_of,
    is_online_group,
    numbered,
    parts_with_kind,
    set_voice_format,
    set_voice_numbers,
    tab_parts,
    voice_format,
    voice_numbers,
)

TAB_TITLES = {
    ALL_GROUP: "All Voices",
    WINDOWS: "Windows", PIPER: "Piper", KOKORO: "Kokoro",
    **{engine_id: engine.LABEL for engine_id, engine in online_voices.ENGINES.items()},
    CUSTOM: "Customized",
}
# How wide the list of voices starts out.
BROWSER_WIDTH = 805
EMPTY_WARNING = "This list can't be empty. One voice has to stay."


class _StayOpenMenu(QMenu):
    """A menu of ticks: picking one flips it and the menu stays open, so several can be picked in a row."""

    def mouseReleaseEvent(self, event) -> None:
        action = self.actionAt(event.position().toPoint())
        if action is not None and action.isCheckable() and action.isEnabled():
            action.trigger()
            return  # Not passed on: that would close the menu.
        super().mouseReleaseEvent(event)

    def keyPressEvent(self, event) -> None:
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter, Qt.Key.Key_Space):
            action = self.activeAction()
            if action is not None and action.isCheckable():
                action.trigger()
                return
        super().keyPressEvent(event)


class VoiceManagerPage(QWidget):
    # My Voices, or what can be in it, changed (so dropdowns can update).
    voices_changed = Signal()
    # The page was shown (the dot on its tab for an update has been seen).
    shown = Signal()
    # Download or Add Voices asked to go to the Add-ons tab.
    open_add_ons_requested = Signal()
    # The parts of a voice that are shown were changed (so they can be saved).
    format_changed = Signal()
    # The Quick Listen text (under the dropdown to try) was changed.
    quick_listen_changed = Signal()

    def __init__(self, tts_service: TtsService, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.tts_service = tts_service
        # The voices in My Voices that can be used now (the others have no add-on).
        self._mine_usable: list[str] = []

        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 16, 20, 20)
        layout.setSpacing(10)

        # The voices of an engine (or all) in a list, and My Voices; a handle between them can be dragged.
        body = QSplitter(Qt.Orientation.Horizontal, self)
        self._body = body
        # The list of voices starts this wide (the first time the page shows); the divider can be dragged.
        self._sized_body = False
        body.setChildrenCollapsible(False)
        # Add and Remove are on each voice.
        self._browser = VoiceBrowser(self)
        self._browser.play_requested.connect(self._play_voice)
        self._browser.menu_requested.connect(self._show_voice_menu)
        self._browser.picked_changed.connect(lambda _voice: self._on_selection_changed(None))
        body.addWidget(self._browser)

        # Between the two lists: Add puts the picked voice in My Voices, Remove takes the highlighted ones out.
        middle = QWidget(self)
        middle_layout = QVBoxLayout(middle)
        middle_layout.setContentsMargins(4, 0, 4, 0)
        middle_layout.addStretch()
        self._add_button = QPushButton("Add \u2192", self)
        self._add_button.setAccessibleName("Add to My Voices")
        self._add_button.setAccessibleDescription("Put the voice picked in the list on the left into My Voices")
        self._add_button.clicked.connect(self._on_add)
        middle_layout.addWidget(self._add_button)
        self._remove_button = QPushButton("\u2190 Remove", self)
        self._remove_button.setAccessibleName("Remove from My Voices")
        self._remove_button.setAccessibleDescription(
            "Take the selected voices out of the dropdowns. They stay installed and can be added again"
        )
        self._remove_button.clicked.connect(self._on_remove)
        middle_layout.addWidget(self._remove_button)
        middle_layout.addStretch()
        middle.setFixedWidth(max(self._add_button.sizeHint().width(), self._remove_button.sizeHint().width()) + 12)
        body.addWidget(middle)
        body.setCollapsible(1, False)

        mine_panel = QWidget(self)
        mine = QVBoxLayout(mine_panel)
        mine.setContentsMargins(8, 0, 0, 0)
        # A heading with a line after it, like the sections of the other pages.
        mine_heading = QHBoxLayout()
        mine_title = QLabel("Customize the Voice Dropdown", self)
        mine_title.setStyleSheet("font-weight: bold; font-size: 14px;")
        mine_heading.addWidget(mine_title)
        mine_line = QFrame(self)
        mine_line.setFrameShape(QFrame.Shape.HLine)
        mine_line.setStyleSheet("color: #b9c7d6;")
        mine_heading.addWidget(mine_line, 1)
        mine.addLayout(mine_heading)
        note = QLabel("Choose which installed voices show up in every voice dropdown.", self)
        note.setStyleSheet(SECONDARY_TEXT_STYLE)
        note.setWordWrap(True)
        mine.addWidget(note)
        # Under the title: shown when voices in My Voices are missing (greyed), and why.
        self._missing_note = QLabel(self)
        self._missing_note.setStyleSheet(ERROR_TEXT_STYLE)
        self._missing_note.setWordWrap(True)
        self._missing_note.hide()
        mine.addWidget(self._missing_note)
        # Takes every voice that can't work now out of My Voices, so the warning goes away (Undo brings them back).
        self._remove_missing_button = QPushButton(self)
        self._remove_missing_button.setAccessibleDescription(
            "Take the voices that are missing their add-on or original voice out of My Voices. Undo brings them back"
        )
        self._remove_missing_button.clicked.connect(self._on_remove_missing)
        self._remove_missing_button.hide()
        mine.addWidget(self._remove_missing_button, 0, Qt.AlignmentFlag.AlignLeft)
        self._all_missing: list[str] = []
        # Also under the title: downloaded voices that have an update, with a button that goes to them.
        self._update_row = QWidget(self)
        update_layout = QHBoxLayout(self._update_row)
        update_layout.setContentsMargins(0, 0, 0, 0)
        self._update_note = QLabel(self._update_row)
        self._update_note.setStyleSheet(f"font-weight: bold; color: {UPDATE_COLOR};")
        update_layout.addWidget(self._update_note)
        self._update_button = QPushButton("Download or Add Voices...", self._update_row)
        self._update_button.setAccessibleDescription("Open Download or Add Voices showing the voices that are downloaded, where each one with an update has an Update button")
        self._update_button.clicked.connect(self.show_installed_voices)
        update_layout.addWidget(self._update_button)
        update_layout.addStretch()
        self._update_row.hide()
        mine.addWidget(self._update_row)
        # Which parts of a voice are shown, here and in every dropdown (put above the dropdown to try, further down).
        format_row = QHBoxLayout()
        format_row.addWidget(QLabel("Format:", self))
        # One button that opens a list of ticks; the list stays open while several are picked.
        self._format_boxes: dict[str, QAction] = {}
        format_button = self._format_button = QPushButton("select...", self)
        format_button.setAccessibleName("Format")
        format_button.setAccessibleDescription("Choose which parts of a voice show in the lists and dropdowns")
        format_menu = _StayOpenMenu(format_button)
        for part, text in (("number", "Number"), ("system", "System"), ("language", "Language"), ("type", "Type")):
            box = QAction(text, self)  # Owned by the page: one owned by the menu can be gone while it is still asked about.
            format_menu.addAction(box)
            box.setCheckable(True)
            box.setChecked(voice_numbers() if part == "number" else part in voice_format())
            box.toggled.connect(self._on_format_toggled)
            self._format_boxes[part] = box
        format_button.setMenu(format_menu)
        format_row.addWidget(format_button)
        format_row.addStretch()
        self._list = self._build_list("My Voices", self._on_remove)
        self._list.setItemDelegate(ColumnsDelegate(self._list))
        # The order here is the order in every voice dropdown: up and down arrows to the right of the list.
        list_row = QHBoxLayout()
        list_row.addWidget(self._list, 1)
        arrows = QVBoxLayout()
        arrows.addStretch()
        self._move_up_button = QPushButton("▲", self)
        self._move_up_button.setAccessibleName("Move Up")
        self._move_up_button.setToolTip("Move up")
        self._move_up_button.setAccessibleDescription("Move the selected voices up, so they come earlier in the dropdowns")
        self._move_up_button.clicked.connect(lambda: self._on_move(-1))
        arrows.addWidget(self._move_up_button)
        self._move_down_button = QPushButton("▼", self)
        self._move_down_button.setAccessibleName("Move Down")
        self._move_down_button.setToolTip("Move down")
        self._move_down_button.setAccessibleDescription("Move the selected voices down, so they come later in the dropdowns")
        self._move_down_button.clicked.connect(lambda: self._on_move(1))
        arrows.addWidget(self._move_down_button)
        for arrow in (self._move_up_button, self._move_down_button):
            arrow.setFixedWidth(arrow.fontMetrics().horizontalAdvance("▲") + 24)
        arrows.addStretch()
        list_row.addLayout(arrows)
        mine.addLayout(list_row, 1)
        edit_row = QHBoxLayout()
        self._undo_button = QPushButton("Undo", self)
        self._undo_button.setAccessibleDescription("Undo the last change to My Voices")
        self._undo_button.clicked.connect(self._on_undo)
        edit_row.addWidget(self._undo_button)
        self._redo_button = QPushButton("Redo", self)
        self._redo_button.setAccessibleDescription("Do again what Undo took back")
        self._redo_button.clicked.connect(self._on_redo)
        edit_row.addWidget(self._redo_button)
        edit_row.addStretch()
        mine.addLayout(edit_row)
        # The changes made to My Voices (each the whole list as it was), for Undo and Redo.
        self._undo_stack: list[list[str]] = []
        self._redo_stack: list[list[str]] = []
        for key, handler in (("Ctrl+Z", self._on_undo), ("Ctrl+Y", self._on_redo)):
            shortcut = QShortcut(QKeySequence(key), self._list)
            shortcut.setContext(Qt.ShortcutContext.WidgetShortcut)
            shortcut.activated.connect(handler)
        for key, step in (("Alt+Up", -1), ("Alt+Down", 1)):
            shortcut = QShortcut(QKeySequence(key), self._list)
            shortcut.setContext(Qt.ShortcutContext.WidgetShortcut)
            shortcut.activated.connect(lambda step=step: self._on_move(step))
        mine.addLayout(format_row)
        # A dropdown made like the ones everywhere else, to see the format as it will look and to hear a voice.
        # The label sits above the dropdown, so the dropdown gets the whole width.
        try_row = QVBoxLayout()
        try_row.addWidget(QLabel("Try the dropdown:", self))
        self._try_combo = VoiceComboBox(self)
        # Only as wide as the space it gets: its longest voice would otherwise make the right side wider than the left.
        self._try_combo.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self._try_combo.setMinimumContentsLength(12)
        self._try_combo.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
        self._try_combo.setAccessibleName("Voice dropdown to try")
        self._try_combo.setAccessibleDescription("Shows My Voices the way every voice dropdown does")
        try_row.addWidget(self._try_combo)
        mine.addLayout(try_row)
        # Under it: what the Listen button on a voice in the lists says.
        mine.addWidget(QLabel("Quick Listen:", self))
        quick_row = QHBoxLayout()
        self._quick_edit = QLineEdit(QUICK_LISTEN_DEFAULT, self)
        self._quick_edit.setAccessibleName("Quick Listen text")
        self._quick_edit.setAccessibleDescription("What a voice says when you press its Listen button in the voice list")
        self._quick_edit.editingFinished.connect(self.quick_listen_changed)
        quick_row.addWidget(self._quick_edit, 1)
        # Back to the words the program started with.
        self._quick_default = QPushButton("Default", self)
        self._quick_default.setAccessibleDescription("Put back the words Quick Listen says when the program is new")
        self._quick_default.clicked.connect(self._reset_quick_listen)
        self._quick_edit.textChanged.connect(self._update_quick_default)
        quick_row.addWidget(self._quick_default)
        mine.addLayout(quick_row)
        self._update_quick_default()
        quick_note = QLabel("This is what the Listen button on a voice in the list says.", self)
        quick_note.setStyleSheet(SECONDARY_TEXT_STYLE)
        quick_note.setWordWrap(True)
        mine.addWidget(quick_note)
        # Shown while every voice in My Voices is highlighted, since removing them all isn't allowed.
        self._empty_warning = QLabel(EMPTY_WARNING, self)
        self._empty_warning.setStyleSheet(ERROR_TEXT_STYLE)
        self._empty_warning.setWordWrap(True)
        self._empty_warning.hide()
        mine.addWidget(self._empty_warning)
        body.addWidget(mine_panel)
        body.setStretchFactor(0, 3)
        body.setStretchFactor(1, 0)
        body.setStretchFactor(2, 2)
        layout.addWidget(body, 1)

        buttons = QHBoxLayout()
        self._preview_button = QPushButton("Voice Preview", self)
        self._preview_button.setAccessibleDescription("Hear any installed voice say a sentence you type")
        self._preview_button.setIcon(speaker_icon())
        self._preview_button.setStyleSheet(GREEN_BUTTON_STYLE)
        self._preview_button.clicked.connect(self._preview_panel_open)
        buttons.addWidget(self._preview_button)
        self._custom_button = QPushButton("Create Custom Voice", self)
        self._custom_button.setAccessibleDescription(
            "Make your own voice from the selected voice, or change the selected custom voice"
        )
        self._custom_button.setStyleSheet(ADD_BUTTON_STYLE)
        self._custom_button.clicked.connect(self._custom_panel_open)
        buttons.addWidget(self._custom_button)
        self._download_button = QPushButton("Download or Add Voices", self)
        self._download_button.setAccessibleDescription("Download voices, or remove the ones you have downloaded")
        self._download_button.setStyleSheet(ADD_BUTTON_STYLE)
        self._download_button.clicked.connect(lambda: self._download_panel.slide_in())
        buttons.addWidget(self._download_button)
        buttons.addStretch()
        layout.addLayout(buttons)

        self._preview_panel = PreviewPanel(tts_service, self._installed_voice_names, self)
        self._preview_panel.closed.connect(lambda: self._preview_button.setFocus())
        self._browser.add_voices_requested.connect(self._open_download_on)
        self._download_panel = DownloadVoicesPanel(self)
        self._download_panel.voices_changed.connect(self._on_voices_changed)
        self._download_panel.open_add_ons_requested.connect(self.open_add_ons_requested)
        self._download_panel.play_requested.connect(self._play_online_voice)
        self._download_panel.voice_menu_requested.connect(self._show_download_menu)
        self._download_panel.closed.connect(lambda: self._download_button.setFocus())
        self._custom_panel = CustomVoicesPanel(tts_service, self.system_voices, self)
        self._custom_panel.voices_changed.connect(self._on_voices_changed)
        self._custom_panel.closed.connect(lambda: self._custom_button.setFocus())

        self.first_focus_widget = self._browser.first_focus_widget()
        self.refresh()

    def _build_list(self, accessible_name: str, on_activated) -> QListWidget:
        """A list of voices. Enter or a double-click on one does `on_activated`."""
        voices = QListWidget(self)
        voices.setAccessibleName(accessible_name)
        voices.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        # A voice is never so wide it needs scrolling sideways.
        voices.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        voices.itemSelectionChanged.connect(lambda: self._on_selection_changed(voices))
        voices.itemActivated.connect(lambda _item: on_activated())
        # Right-click (or the menu key) on a voice offers Customize Voice and Voice Preview.
        voices.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        voices.customContextMenuRequested.connect(lambda position: self._show_list_menu(voices, position))
        return voices

    # -- the voices -----------------------------------------------------------------------

    def system_voices(self) -> list[str]:
        """The Windows voices, or none where there's no such engine."""
        if not tts_service_module.AVAILABLE_ENGINES:
            return []
        try:
            return self.tts_service.system_voices()
        except RuntimeError:
            return []

    def _installed_voice_names(self) -> list[str]:
        return voice_library.available(self.system_voices())

    def refresh(self) -> None:
        """Show every list as it is now, keeping the selected voices."""
        system = self.system_voices()
        installed = voice_library.available(system)
        numbers = {voice: number for number, voice in enumerate(installed, start=1)}
        listing = voice_library.listing(system)
        mine = [voice for voice, usable in listing if usable]
        self._mine_usable = mine
        tried = self._try_combo.currentData()
        self._try_combo.fill([(numbers[voice], voice) for voice in mine])
        self._try_combo.setCurrentIndex(max(self._try_combo.findData(tried), 0))

        # It mixes kinds of voice, so each line says which kind it is. A voice whose add-on is gone stays, greyed.
        missing = {voice for voice, usable in listing if not usable}
        self._show_missing_note(missing)
        self._fill(
            self._list,
            [
                (
                    voice,
                    "\t".join(numbered(numbers[voice], parts_with_kind(voice)))
                    if voice in numbers
                    else "\t".join(["-", KIND_NAMES.get(group_of(voice), ""), _plain_name(voice), "(missing add-on)"]),
                )
                for voice, _usable in listing
            ],
            tooltips={voice: full_text(numbers[voice], voice) for voice in mine}
            | {
                voice: f"{KIND_NAMES.get(group_of(voice), 'Its add-on')} is not installed, so this voice is not in the "
                "dropdowns. It stays here, and works again when the add-on is back."
                for voice in missing
            },
            missing=missing,
        )
        mine_set = set(mine)
        entries: dict[str, list[VoiceEntry]] = {group: [] for group in TAB_TITLES}
        for voice in installed:
            group = group_of(voice)
            parts = tab_parts(group, voice)
            details = [part for part in parts[1:] if part]
            if group != CUSTOM:
                # The Type column says the voice's kind without the "Type:" in front of it, or just where it runs (Local, Online) when it has none.
                where = "Online" if is_online_group(group) else "Local"
                kind = re.sub(r"^\w+: ", "", details[1]) if len(details) > 1 else ""
                details = [*(details[:1] or [""]), kind or where]
            entry = VoiceEntry(voice, numbers[voice], parts[0], details, voice in mine_set, KIND_NAMES.get(group, ""))
            entries[group].append(entry)
            entries[ALL_GROUP].append(entry)
        # A custom voice whose original voice is gone stays in the Customized tab, greyed, so it never looks deleted.
        installed_set = set(installed)
        for made in voice_library.custom_voices:
            if made.label in installed_set:
                continue
            try:
                parts = tab_parts(CUSTOM, made.label)
            except Exception:
                logging.getLogger(__name__).debug("Couldn't describe a custom voice with no original voice", exc_info=True)
                continue
            details = [part for part in parts[1:] if part]
            entries[CUSTOM].append(
                VoiceEntry(made.label, 0, parts[0], [*(details[:1] or [""]), "Original voice missing"], False,
                           KIND_NAMES.get(CUSTOM, ""), missing=True)
            )
        messages = {}
        for group in TAB_TITLES:
            engine = TAB_TITLES[group]
            if group == ALL_GROUP:
                messages[group] = "No voices yet. Press Download or Add Voices."
            elif is_online_group(group):
                messages[group] = f"No {engine} voices added yet. Press Download or Add Voices, then pick {engine}."
            elif group == CUSTOM:
                messages[group] = "No customized voices yet. Press the cog on a voice, or Create Custom Voice."
            else:
                messages[group] = f"No {engine} voices downloaded yet. Press Download or Add Voices, then pick {engine}."
        # A tab only shows for an engine that's there.
        shown = {
            ALL_GROUP: True,
            WINDOWS: bool(system),
            PIPER: piper_service.is_installed(),
            KOKORO: kokoro_service.is_installed(),
            **{engine_id: engine.is_installed() for engine_id, engine in online_voices.ENGINES.items()},
            CUSTOM: True,
        }
        self._browser.set_groups([group for group in TAB_TITLES if shown[group]], TAB_TITLES)
        self._browser.set_voices(entries, messages)
        self._update_buttons()

    def _show_missing_note(self, missing: set[str]) -> None:
        """Says why some voices in My Voices are greyed: the add-on they need is not installed (or not on)."""
        self._all_missing = sorted(missing)
        count_all = len(missing)
        self._remove_missing_button.setText(f"Remove {count_all} Missing Voice{'' if count_all == 1 else 's'}")
        self._remove_missing_button.setVisible(bool(missing))
        # Customized voices whose original voice is gone are told about in the Customized tab, with a red dot on it.
        custom =sorted(voice for voice in missing if group_of(voice) == CUSTOM)
        if custom:
            names = "\n".join(f"      {_plain_name(voice)}" for voice in custom)
            self._browser.set_warnings({
                CUSTOM: f"{len(custom)} customized voice{'' if len(custom) == 1 else 's'} in My Voices "
                f"{'is' if len(custom) == 1 else 'are'} missing the original voice, so "
                f"{'it does' if len(custom) == 1 else 'they do'} not work:\n{names}"
            })
        else:
            self._browser.set_warnings({})
        missing = {voice for voice in missing if group_of(voice) != CUSTOM}
        if not missing:
            self._missing_note.hide()
            return
        per_kind: dict[str, list[str]] = {}
        for voice in sorted(missing):
            group = group_of(voice)
            kind = KIND_NAMES.get(group, "") or "Add-on"
            if is_online_group(group) or group == KOKORO:
                kind = f"{kind} Voices add-on"  # Says what is missing: the add-on of that name.
            per_kind.setdefault(kind, []).append(_plain_name(voice))
        count = len(missing)
        extra = {"Windows": " (no longer installed on this computer)", "Custom": " (its original voice is missing)"}
        lines = []
        for kind, names in sorted(per_kind.items()):
            number = len(names)
            lines.append(f"• {kind}{extra.get(kind, '')}: {number} voice{'' if number == 1 else 's'}")
            lines.extend(f"      {name}" for name in names)
        self._missing_note.setText(
            f"{count} Voice{'' if count == 1 else 's'} Missing Add-on to Function\n" + "\n".join(lines)
        )
        self._missing_note.show()

    def _fill(
        self,
        voices: QListWidget,
        entries: list[tuple[str, str]],
        empty_message: str = "",
        tooltips: dict | None = None,
        missing: set[str] | None = None,
    ) -> None:
        """entries are (voice name, text shown). Keeps what was selected. With
        no entries, empty_message is shown in the list instead, a line per item. Hovering over a voice shows
        its tooltip (by voice name), or else all the parts shown."""
        chosen = {item.data(Qt.ItemDataRole.UserRole) for item in voices.selectedItems()}
        current = voices.currentRow()
        voices.blockSignals(True)
        voices.clear()
        for voice, text in entries:
            item = QListWidgetItem(text)
            item.setData(Qt.ItemDataRole.UserRole, voice)
            item.setData(MISSING_ROLE, voice in (missing or ()))
            if "\t" in text:
                # What screen readers say, without the column gaps.
                if voice_numbers() or (isinstance(voices.itemDelegate(), ColumnsDelegate) and voices.itemDelegate().always_numbered):
                    number, *parts = text.split("\t")
                    item.setData(Qt.ItemDataRole.AccessibleTextRole, f"{number} {', '.join(parts)}")
                else:
                    parts = text.split("\t")
                    item.setData(Qt.ItemDataRole.AccessibleTextRole, ", ".join(parts))
                # Hovering over a voice shows all of it, where a long name was cut short or a part is turned off.
                item.setToolTip((tooltips or {}).get(voice) or ", ".join(parts))
            voices.addItem(item)
            item.setSelected(voice in chosen)
        delegate = voices.itemDelegate()
        if isinstance(delegate, ColumnsDelegate):
            # With no voices the message lines are what it draws, so they need a column too.
            shown = [text for _, text in entries] or empty_message.split("\n")
            delegate.set_columns([text for text in shown if text], voices.fontMetrics())
            voices.viewport().update()
        if not entries and empty_message:
            # Lines of text, not voices: they can't be selected.
            for line in empty_message.split("\n"):
                message = QListWidgetItem(line)
                message.setFlags(Qt.ItemFlag.ItemIsEnabled)  # Readable, and a screen reader can reach it, but not selectable.
                voices.addItem(message)
        elif not voices.selectedItems() and voices.count():
            # The row the keyboard is on, without highlighting it: a highlighted row in a
            # list nobody picked from would look like something picked.
            row = min(max(current, 0), voices.count() - 1)
            voices.selectionModel().setCurrentIndex(voices.model().index(row, 0), QItemSelectionModel.SelectionFlag.NoUpdate)
        voices.blockSignals(False)

    def _selected(self, voices: QListWidget) -> list[str]:
        return [item.data(Qt.ItemDataRole.UserRole) for item in voices.selectedItems()]

    def forget_voice_catalog(self) -> None:
        """The list of downloadable voices was refreshed in the background."""
        self._download_panel.forget_catalog()

    def _open_download_on(self, group: str) -> None:
        """The button of an empty tab: Download or Add Voices, on that tab's engine."""
        self._download_panel.slide_in(engine_id=group)

    def show_installed_voices(self) -> None:
        """Opens Download or Add Voices showing only the voices that are downloaded (where a voice with an update has its Update button)."""
        self._download_panel.slide_in(installed_only=True)

    def notify_voices_changed(self) -> None:
        """Something outside this page changed what voices exist (an add-on was
        installed or uninstalled)."""
        self._on_voices_changed()
        self._download_panel.refresh_engines()

    def refresh_update_note(self) -> None:
        """Says how many downloaded voices have an update (from the last update check), or nothing."""
        count = len(piper_service.voices_with_updates()) + len(kokoro_service.voices_with_updates())
        self._update_note.setText(f"{count} downloaded voice{'s' if count != 1 else ''} with an update")
        self._update_row.setVisible(count > 0)

    def showEvent(self, event) -> None:
        super().showEvent(event)
        self.refresh_update_note()
        self.shown.emit()
        if not self._sized_body:
            self._sized_body = True
            QTimer.singleShot(0, self._size_body)
        # A Windows voice may have been added since last time.
        if tts_service_module.AVAILABLE_ENGINES:
            try:
                before = self.tts_service.system_voices()
                self.tts_service.refresh_system_voices()
                if self.tts_service.system_voices() != before:
                    self._on_voices_changed()
            except RuntimeError:
                pass

    def _size_body(self) -> None:
        total = self._body.width()
        middle = self._body.widget(1).width()
        # As wide as asked, but My Voices keeps at least 300 on a small window.
        wide = max(min(BROWSER_WIDTH, total - middle - 300), 300)
        self._body.setSizes([wide, middle, max(total - wide - middle, 0)])

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        for panel in (self._preview_panel, self._download_panel, self._custom_panel):
            panel.fit_to_page()

    def _on_selection_changed(self, voices: QListWidget | None) -> None:
        if voices is not None and voices.selectedItems():
            # Only one place is highlighted at a time, so it's plain which voice Remove, Voice Preview and Create
            # Custom Voice are about: the highlighted one.
            self._browser.pick(None)
        elif voices is None and self._browser.picked() is not None:
            # A voice picked on the left that is in My Voices is marked there too, so Remove takes it out.
            picked = self._browser.picked()
            self._list.blockSignals(True)
            self._list.clearSelection()
            for row in range(self._list.count()):
                if self._list.item(row).data(Qt.ItemDataRole.UserRole) == picked:
                    self._list.item(row).setSelected(True)
                    self._list.scrollToItem(self._list.item(row))
            self._list.blockSignals(False)
        self._update_buttons()

    def _update_buttons(self) -> None:
        # The dropdowns always need at least one voice to offer.
        selected = self._selected(self._list)
        selected_usable = len([voice for voice in selected if voice in self._mine_usable])
        picked = self._browser.picked()
        self._add_button.setEnabled(
            picked is not None and not self._browser.is_missing(picked) and picked not in self._selected_all(self._list)
        )
        self._remove_button.setEnabled(bool(selected) and (selected_usable == 0 or selected_usable < len(self._mine_usable)))
        self._undo_button.setEnabled(bool(self._undo_stack))
        self._redo_button.setEnabled(bool(self._redo_stack))
        rows = [self._list.row(item) for item in self._list.selectedItems()]
        self._move_up_button.setEnabled(bool(rows) and min(rows) > 0)
        self._move_down_button.setEnabled(bool(rows) and max(rows) < self._list.count() - 1)
        all_selected = selected_usable > 0 and selected_usable >= len(self._mine_usable)
        if all_selected and not self._empty_warning.isVisible():
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self._list, EMPTY_WARNING))
        self._empty_warning.setVisible(all_selected)
        self._preview_button.setEnabled(bool(self._installed_voice_names()))
        # A custom voice is made from the selected voice (or changed, if it's a custom one).
        # The panel has its own "Based on" choice, so a voice doesn't have to be picked first.
        self._custom_button.setEnabled(any(group_of(voice) != CUSTOM and not is_online_group(group_of(voice)) for voice in self._installed_voice_names()))

    def _on_voices_changed(self) -> None:
        self.refresh()
        self.refresh_update_note()
        self.voices_changed.emit()

    def _on_format_toggled(self) -> None:
        # The name always shows: without it the voices can't be told apart.
        shown = [part for part, box in self._format_boxes.items() if box.isChecked() and part != "number"]
        set_voice_format([*shown, "name"])
        set_voice_numbers(self._format_boxes["number"].isChecked())
        self._on_voices_changed()  # The lists here and the dropdowns everywhere are made again.
        self.format_changed.emit()

    def apply_format(self, parts: list[str], numbers: bool = True) -> None:
        """Shows the saved format, without reporting it as a change."""
        set_voice_format(list(parts))
        set_voice_numbers(numbers)
        for part, box in self._format_boxes.items():
            box.blockSignals(True)
            box.setChecked(numbers if part == "number" else part in voice_format())
            box.blockSignals(False)
        self.refresh()
        self.voices_changed.emit()

    def voice_format(self) -> list[str]:
        return voice_format()


    def voice_numbers(self) -> bool:
        return voice_numbers()

    # -- actions -------------------------------------------------------------------------------

    def _set_mine(self, voices: list[str]) -> None:
        """Changes My Voices; the list as it was is kept for Undo."""
        old = self._selected_all(self._list)
        if voices == old:
            return
        self._undo_stack.append(old)
        del self._undo_stack[:-50]
        self._redo_stack.clear()
        voice_library.set_my_voices(voices)

    def _on_undo(self) -> None:
        if not self._undo_stack:
            return
        self._redo_stack.append(self._selected_all(self._list))
        voice_library.set_my_voices(self._undo_stack.pop())
        self._list.setFocus()  # A button that is about to be disabled can't keep the focus (it drops on the sidebar).
        self._announce("Undone")
        self._on_voices_changed()

    def _on_redo(self) -> None:
        if not self._redo_stack:
            return
        self._undo_stack.append(self._selected_all(self._list))
        voice_library.set_my_voices(self._redo_stack.pop())
        self._list.setFocus()
        self._announce("Done again")
        self._on_voices_changed()

    def _on_add(self) -> None:
        """Puts the voice picked in the left list into My Voices."""
        voice = self._browser.picked()
        mine = self._selected_all(self._list)
        if voice is None or voice in mine:
            return
        self._browser.focus_list()  # The button is about to be disabled; the focus must not drop on the sidebar.
        self._set_mine([*mine, voice])
        self._announce("Added to My Voices")
        self._on_voices_changed()
        self._on_selection_changed(None)  # The voice is in My Voices now: marked there, so Remove can take it out.

    def quick_listen_text(self) -> str:
        """What the Listen buttons in the voice lists say (the default if the box is empty)."""
        return self._quick_edit.text().strip() or QUICK_LISTEN_DEFAULT

    def set_quick_listen_text(self, text: str) -> None:
        self._quick_edit.setText(text or QUICK_LISTEN_DEFAULT)

    def _update_quick_default(self) -> None:
        """The Default button is there to use when the words are not the first ones."""
        different = self._quick_edit.text().strip() != QUICK_LISTEN_DEFAULT
        if not different and self._quick_default.hasFocus():
            self._quick_edit.setFocus()  # The focus must not drop on the sidebar when the button is switched off.
        self._quick_default.setEnabled(different)

    def _reset_quick_listen(self) -> None:
        self._quick_edit.setText(QUICK_LISTEN_DEFAULT)
        self._quick_edit.setFocus()
        self.quick_listen_changed.emit()  # It is saved like any other change of the words.

    def _play_voice(self, voice: str) -> None:
        """Hears the voice say the Quick Listen text (set under the dropdown to try)."""
        try:
            read_service.speak_text(self.tts_service, self.quick_listen_text(), voice)
        except (ValueError, RuntimeError, OSError):
            self._announce("This voice can't speak right now.")

    @staticmethod
    def _label_for_key(engine_id: str, key: str) -> str:
        """The name a voice from the Download or Add Voices list has everywhere else."""
        if engine_id == "piper":
            return piper_service.label_for_key(key)
        if engine_id == "kokoro":
            return kokoro_service.label_for_key(key)
        return online_voices.ENGINES[engine_id].label_for_key(key)

    def _show_download_menu(self, engine_id: str, key: str, global_position) -> None:
        """Right-click on a downloaded voice in Download or Add Voices: hear it, put it in My Voices, customize it or preview it."""
        voice = self._label_for_key(engine_id, key)
        menu = QMenu(self)
        menu.addAction("Listen").triggered.connect(lambda: self._play_voice(voice))
        in_mine = voice in self._selected_all(self._list)
        add = menu.addAction("Already in My Voices" if in_mine else "Add to My Voices")
        add.setEnabled(not in_mine)
        add.triggered.connect(lambda: self._add_voice_to_mine(voice))
        # These open their own panel, which takes the place of the Download or Add Voices window.
        menu.addAction("Customize Voice").triggered.connect(lambda: self._open_over_download(self._custom_panel, voice))
        menu.addAction("Voice Preview").triggered.connect(lambda: self._open_over_download(self._preview_panel, voice))
        menu.exec(global_position)

    def _open_over_download(self, panel, voice: str) -> None:
        self._download_panel.slide_out()
        panel.slide_in(voice)

    def _add_voice_to_mine(self, voice: str) -> None:
        mine = self._selected_all(self._list)
        if voice in mine:
            return
        self._set_mine([*mine, voice])
        self._announce("Added to My Voices")
        self._on_voices_changed()

    def _play_online_voice(self, engine_id: str, key: str, name: str) -> None:
        """An online voice in the Download or Add Voices window says the Quick Listen text, before it is added."""
        label = online_voices.ENGINES[engine_id].label_for_key(key)
        try:
            read_service.speak_text(self.tts_service, self.quick_listen_text(), label)
        except (ValueError, RuntimeError, OSError):
            self._announce("This voice can't speak right now.")

    def _on_remove(self) -> None:
        selected = self._selected(self._list)
        usable = [voice for voice in selected if voice in self._mine_usable]
        if not selected or (usable and len(usable) >= len(self._mine_usable)):
            return
        row = self._list.currentRow()
        self._list.setFocus()  # The button may be disabled by this; the focus must not drop on the sidebar.
        self._set_mine([voice for voice in self._selected_all(self._list) if voice not in selected])
        self._announce(f"Removed {len(selected)} voice{'s' if len(selected) > 1 else ''} from My Voices")
        self._on_voices_changed()
        self._select_row_near(self._list, row)

    def _on_remove_missing(self) -> None:
        """Takes the voices that can't work now (their add-on or original voice is gone) out of My Voices."""
        gone = set(self._all_missing)
        if not gone:
            return
        names = "\n".join(f"    {_plain_name(voice)}" for voice in self._all_missing)
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Icon.Warning)
        box.setWindowTitle("Remove Missing Voices")
        box.setText(f"Remove {len(gone)} missing voice{'' if len(gone) == 1 else 's'} from My Voices?")
        box.setInformativeText(
            f"These voices can't be used now:\n{names}\n\n"
            "They only leave My Voices. Nothing is uninstalled, and Undo brings them back."
        )
        remove = box.addButton("Remove", QMessageBox.ButtonRole.DestructiveRole)
        keep = box.addButton("Keep Them", QMessageBox.ButtonRole.RejectRole)
        box.setDefaultButton(keep)
        box.setEscapeButton(keep)
        box.exec()
        if box.clickedButton() is not remove:
            return
        self._list.setFocus()  # The button is about to be hidden; the focus must not drop on the sidebar.
        self._set_mine([voice for voice in self._selected_all(self._list) if voice not in gone])
        self._announce(f"Removed {len(gone)} missing voice{'s' if len(gone) > 1 else ''} from My Voices")
        self._on_voices_changed()

    def _on_move(self, step: int) -> None:
        """Moves the selected My Voices one place up (-1) or down (1), where they stand in every dropdown."""
        order = self._selected_all(self._list)
        picked = [item.isSelected() for item in (self._list.item(row) for row in range(self._list.count()))]
        if not any(picked):
            return
        rows = range(len(order)) if step < 0 else range(len(order) - 1, -1, -1)
        for row in rows:
            neighbor = row + step
            if picked[row] and 0 <= neighbor < len(order) and not picked[neighbor]:
                order[row], order[neighbor] = order[neighbor], order[row]
                picked[row], picked[neighbor] = picked[neighbor], picked[row]
        moved = [voice for voice, was_picked in zip(order, picked) if was_picked]
        self._set_mine(order)
        self._announce(f"Moved {'up' if step < 0 else 'down'}")
        self._on_voices_changed()
        for row in range(self._list.count()):
            if self._list.item(row).data(Qt.ItemDataRole.UserRole) in moved:
                self._list.setCurrentRow(row, QItemSelectionModel.SelectionFlag.NoUpdate)
                break
        # A button that is now disabled (at the top or bottom) can't keep the focus: that drops it on the sidebar.
        self._list.setFocus()

    def _selected_all(self, voices: QListWidget) -> list[str]:
        """Every voice in the list, in order."""
        return [voices.item(row).data(Qt.ItemDataRole.UserRole) for row in range(voices.count())]

    def _select_row_near(self, voices: QListWidget, row: int) -> None:
        """Keep going from the same place in a list after voices left it."""
        if voices.count():
            voices.clearSelection()
            voices.setCurrentRow(min(max(row, 0), voices.count() - 1))
            voices.setFocus()

    def _show_list_menu(self, voices: QListWidget, position) -> None:
        """The menu for the voice under the pointer in My Voices (or the current one, when the menu was opened from
        the keyboard)."""
        item = voices.itemAt(position) or voices.currentItem()
        voice = item.data(Qt.ItemDataRole.UserRole) if item is not None else None
        if voice is not None:  # Not a voice, e.g. a line saying the list is empty.
            self._show_voice_menu(voice, voices.viewport().mapToGlobal(position), listen=True)

    def _show_voice_menu(self, voice: str, global_position, listen: bool = False) -> None:
        """Customize Voice, Voice Preview, Rename and Delete for a voice (and Listen, in the My Voices list; the
        voice list on the left has a Listen button of its own)."""
        menu = QMenu(self)
        if listen:
            menu.addAction("Listen").triggered.connect(lambda: self._play_voice(voice))
        # An online voice can be customized too: only its pitch changes.
        menu.addAction("Customize Voice").triggered.connect(lambda: self._custom_panel.slide_in(voice))
        menu.addAction("Voice Preview").triggered.connect(lambda: self._preview_panel.slide_in(voice))
        menu.addAction("Rename Voice...").triggered.connect(lambda: self._rename_voice(voice))
        if voice_library.given_name(voice):
            menu.addAction("Use the Voice's Own Name").triggered.connect(lambda: self._set_voice_name(voice, ""))
        if group_of(voice) != WINDOWS:  # Windows' own voices aren't this app's to delete.
            menu.addAction("Delete Voice").triggered.connect(lambda: self._delete_voice(voice))
        menu.exec(global_position)

    def _rename_voice(self, voice: str) -> None:
        """Asks for a name to show for the voice, wherever voices are listed."""
        group = group_of(voice)
        taken = {tab_parts(group_of(other), other)[0] for other in self._installed_voice_names() if other != voice}
        name = ask_new_name(self, "Rename Voice", tab_parts(group, voice)[0], taken)
        if name is not None:
            self._set_voice_name(voice, name)

    def _set_voice_name(self, voice: str, name: str) -> None:
        voice_library.set_given_name(voice, name)
        self._announce("Voice renamed" if name else "Voice has its own name again")
        self._on_voices_changed()

    def _delete_voice(self, voice: str) -> None:
        """Deletes a downloaded Piper or Kokoro voice, or a custom voice, after asking."""
        group = group_of(voice)
        parts = tab_parts(group, voice)
        name = parts[0]
        made = [] if group == CUSTOM else self._custom_voices_made_from(voice)
        if group == CUSTOM:
            text = f"Delete the custom voice {bold(name)}?<br>This can't be undone."
        else:
            text = f"Delete {bold(name)}?<br>You can't use it until you download it again."
            if made:
                # The key words in bold, and one bullet for each voice, easy to read down.
                text += (
                    f"<br><br>{bold('These custom voices will stop working:')}{bullets(made)}"
                    "They are kept, and work again when you download this voice again."
                )
        box = QMessageBox(QMessageBox.Icon.Question, "Voice Manager", text, parent=self)
        box.setTextFormat(Qt.TextFormat.RichText)
        delete = box.addButton("Delete", QMessageBox.ButtonRole.AcceptRole)
        delete_all = box.addButton("Delete Also Custom Voices", QMessageBox.ButtonRole.DestructiveRole) if made else None
        cancel = box.addButton(QMessageBox.StandardButton.Cancel)
        box.setDefaultButton(cancel)
        box.exec()
        clicked = box.clickedButton()
        if clicked is not delete and (delete_all is None or clicked is not delete_all):
            return
        try:
            if clicked is delete_all:
                for custom_name in made:
                    voice_library.delete_custom(custom_name)
            if group == CUSTOM:
                voice_library.delete_custom(next(made.name for made in voice_library.custom_voices if made.label == voice))
            elif group == PIPER:
                piper_service.delete_voice(next(key for key in piper_service.installed_keys() if piper_service.label_for_key(key) == voice))
            elif group == KOKORO:
                kokoro_service.delete_voice(kokoro_service.key_for_label(voice) or "")
            elif is_online_group(group):
                online_voices.ENGINES[group].remove_voice(online_voices.ENGINES[group].key_for_label(voice) or "")
        except (OSError, StopIteration):
            self._announce("Couldn't delete the voice. Close anything using it and try again.")
            return
        self._announce(f"Deleted {name}")
        self._on_voices_changed()

    def _custom_voices_made_from(self, voice: str) -> list[str]:
        """The names of the custom voices that are made from this voice, which stop
        working without it."""
        key = kokoro_service.key_for_label(voice) if group_of(voice) == KOKORO else next(
            (k for k in piper_service.installed_keys() if piper_service.label_for_key(k) == voice), None
        )
        return [custom.name for custom in voice_library.custom_voices if key and key in (custom.base, custom.blend_with)]

    def _picked_voice(self) -> str | None:
        """The highlighted voice: the picked tile or row, or the only one highlighted in My Voices."""
        if self._browser.picked() is not None:
            # A greyed custom voice has no original voice to preview or customize, so the panels open without one.
            return None if self._browser.is_missing(self._browser.picked()) else self._browser.picked()
        selected = self._selected(self._list)
        return selected[0] if len(selected) == 1 else None

    def _preview_panel_open(self) -> None:
        self._preview_panel.slide_in(self._picked_voice())

    def _custom_panel_open(self) -> None:
        self._custom_panel.slide_in(self._picked_voice())

    def _announce(self, text: str) -> None:
        QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self._list, text))


def _plain_name(voice: str) -> str:
    """A voice's name without the "[Piper] " in front of it."""
    return re.sub(r"^\[[^\]]*\]\s*", "", voice)

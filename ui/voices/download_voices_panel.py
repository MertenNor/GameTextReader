"""Download or Add Voices: a panel that slides in over Voice Manager, listing the voices
an engine offers, with a button per row to download one or remove it again.
The panel only shows and asks; downloading happens in the engine's own service
(services/speech/piper_service.py, services/speech/kokoro_service.py)."""
import html
import os
import threading
from collections import Counter
from collections.abc import Callable
from dataclasses import dataclass

from PySide6.QtCore import QEasingCurve, QPropertyAnimation, Qt, QTimer, Signal
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent, QFont
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from services.addons import addon_service
from services.speech import kokoro_service, online_voices, piper_service, voice_news
from services.system import folders
from services.speech.voice_library_service import voice_library
from ui.widgets.offline_note import OfflineNote
from ui.widgets.delayed_tooltip import DelayedToolTips
from ui.widgets.popup_text import bold, bullets
from ui.constants import DANGER_BUTTON_STYLE, ERROR_TEXT_STYLE, TABLE_HEADER_STYLE
from ui.constants import SCROLL_DELAY_MS, SCROLL_GLIDE_MS, SECONDARY_TEXT_STYLE, UPDATE_COLOR, WARNING_TEXT_STYLE
from ui.widgets.sizes import format_size
from ui.widgets.slide_panel import SLIDE_MS, SlidePanel
from ui.voices.voice_columns import KeepTextColorDelegate
from ui.widgets.wait_bar import DOWNLOAD_BAR_FILLED, DOWNLOAD_BAR_SIZE, WaitBar

ALL_LANGUAGES = "All Languages"
# How long to wait after the last key typed in the search box before the list changes.
SEARCH_DELAY_MS = 200
ROW_HEIGHT = 30
# In All Add-ons the Type column has two lines (where a voice comes from, and its quality under it).
ROW_HEIGHT_TWO_LINES = 44
# The words picked out in the notes under the list.
HIGHLIGHT = "#000000"
VOICE, LANGUAGE, SIZE, QUALITY, PLAY, ACTION = range(6)
MIN_WIDTH = 560
# The list has well over a hundred rows, so they're built in batches this big, letting the window
# stay responsive in between instead of freezing while it builds them all.
ROWS_PER_BATCH = 60
# How many rows above and below the ones in view already have their buttons.
BUTTON_MARGIN = 30
PIPER, KOKORO = "piper", "kokoro"
# What the busy key is while Download All is going: not any one voice's key.
ALL_VOICES = "*"


@dataclass(frozen=True)
class _Engine:
    """What the panel needs from an engine's service. A voice in a catalog has a key, a
    name, a language_name, a quality (whatever the Quality column shows) and a size."""

    label: str
    is_installed: Callable[[], bool]
    # The voices on offer. Slow.
    catalog: Callable[[], list]
    downloaded: Callable[[], set[str]]
    # The downloaded voices that have a newer version.
    updates: Callable[[], set[str]]
    install: Callable
    delete: Callable[[str], None]
    # The Quality column's title, and what it says about a voice.
    quality_header: str
    quality_text: Callable[[object], str]
    note: str
    folder: Callable[[], str | None]
    # What to warn about before a voice is removed ("" for nothing).
    remove_warning: Callable[[object], list[str]]
    # Whether there's a Download All button (for an engine whose voices are all small).
    download_all: bool = False
    # An engine whose voices speak over the internet: nothing to download, a voice is only added.
    online: bool = False
    # What the panel says when the engine isn't there (None: it isn't installed).
    missing_text: str | None = None


def _piper_remove_warning(voice) -> list[str]:
    """The names of the custom voices that stop working when this voice is removed."""
    return [made.name for made in voice_library.custom_voices if made.engine == "piper" and made.base == voice.key]


ENGINES = {
    PIPER: _Engine(
        label="Piper",
        is_installed=piper_service.is_installed,
        catalog=piper_service.catalog,
        downloaded=lambda: set(piper_service.installed_keys()),
        updates=piper_service.voices_with_updates,
        install=piper_service.install_voice,
        delete=piper_service.delete_voice,
        quality_header="Quality",
        quality_text=lambda voice: piper_service.quality_name(voice.quality),
        # What Quality means (measured: a high voice takes about twice as long to start as a low
        # one and is about twice the download).
        note=(
            "Lower quality voices start sooner and are smaller to download.\n"
            "Higher quality voices sound more natural but take longer to start.\n"
            "The list of voices is brought up to date by Check Now in Settings."
        ),
        # The folder all voices are kept in, which holds a folder per engine.
        folder=lambda: os.path.dirname(piper_service.VOICES_DIR),
        remove_warning=_piper_remove_warning,
    ),
    KOKORO: _Engine(
        label="Kokoro",
        is_installed=kokoro_service.is_installed,
        catalog=kokoro_service.catalog,
        downloaded=lambda: set(kokoro_service.voice_keys()),
        updates=kokoro_service.voices_with_updates,
        install=kokoro_service.install_voice,
        delete=kokoro_service.delete_voice,
        quality_header="Gender",
        quality_text=lambda voice: voice.quality,
        note="Each Kokoro voice is a small download. It reads best in the language it's listed under.",
        folder=kokoro_service.voices_folder,
        remove_warning=lambda _voice: [],
        download_all=True,
    ),
}


_ONLINE_NOTES = {
    "google": "Google's voices speak over the internet: the text is sent to Google, and counts against a free amount each month. Standard voices have the most free, and sound the plainest.",
    "openai": "OpenAI's voices speak over the internet: the text is sent to OpenAI, and every character is paid for. Standard starts sooner, HD sounds better. Any voice reads any language.",
    "azure": "Microsoft Azure's voices speak over the internet: the text is sent to Microsoft, and counts against a free amount each month. There are voices for many languages.",
    "elevenlabs": "ElevenLabs' voices speak over the internet: the text is sent to ElevenLabs, and counts against a small free amount each month. They sound very natural, and read many languages.",
}
for _engine in online_voices.ENGINES.values():
    ENGINES[_engine.ID] = _Engine(
        label=f"{_engine.LABEL} (Online)",
        is_installed=_engine.is_installed,
        catalog=_engine.catalog,
        downloaded=lambda engine=_engine: set(engine.added_keys()),
        updates=lambda: set(),
        install=lambda voice, _progress, _cancelled, engine=_engine: engine.add_voice(voice.key),
        delete=_engine.remove_voice,
        quality_header="Type",
        quality_text=lambda voice: voice.quality,
        note=_ONLINE_NOTES[_engine.ID],
        folder=lambda: None,
        remove_warning=lambda _voice: [],
        online=True,
        missing_text=f"{_engine.LABEL} voices aren't set up. Set them up in Add-ons first.",
    )


# Every engine at once: one list to search, where the Type column says which engine a voice is from.
ALL_ENGINES = "all"


def _any_engine_installed() -> bool:
    return any(engine.is_installed() for engine_id, engine in ENGINES.items() if engine_id != ALL_ENGINES)


ENGINES[ALL_ENGINES] = _Engine(
    label="All Add-ons",
    is_installed=_any_engine_installed,
    catalog=lambda: [],
    downloaded=lambda: set(),
    updates=lambda: set(),
    install=lambda *_: None,
    delete=lambda _key: None,
    quality_header="Type",
    quality_text=lambda voice: voice.quality,
    note=(
        "Every add-on in one list. The Type column says <b>where a voice comes from</b>, with its <b>quality</b> under it.<br>"
        f'<span style="color:{HIGHLIGHT}"><b>Lower quality</b></span> voices <span style="color:{HIGHLIGHT}"><b>start sooner</b></span> '
        f'and are <span style="color:{HIGHLIGHT}"><b>smaller</b></span> to download.<br>'
        f'<span style="color:{HIGHLIGHT}"><b>Higher quality</b></span> voices sound '
        f'<span style="color:{HIGHLIGHT}"><b>more natural</b></span> but take <span style="color:{HIGHLIGHT}"><b>longer</b></span> to start.'
    ),
    folder=lambda: None,
    remove_warning=lambda _voice: [],
)


def _format_size(size: int) -> str:
    return format_size(size)


class DownloadVoicesPanel(SlidePanel):
    # My Voices, or the downloaded voices, changed.
    voices_changed = Signal()
    # "Open Add-ons" was pressed: the engine has to be installed first.
    open_add_ons_requested = Signal()
    # The engine, the voices found (or None) and an error message (or "").
    _catalog_found = Signal(str, object, str)
    _progress = Signal(float)
    # "" or an error message.
    _finished = Signal(str)
    # Hear an online voice before adding it: the engine, the voice's key and its name.
    play_requested = Signal(str, str, str)
    # A voice that is downloaded (or added) was right-clicked: the engine, the voice's key and where to show the menu.
    voice_menu_requested = Signal(str, str, object)

    def __init__(self, parent: QWidget) -> None:
        super().__init__(parent, "downloadVoicesPanel")
        # The voices each engine offers, once they've been loaded.
        self._catalogs: dict[str, list] = {}
        self._loading = False
        self._busy_key: str | None = None
        self._cancel = threading.Event()
        self._shown: list = []
        # The engine of each voice in _shown (they differ when All Engines is chosen).
        self._shown_engines: list[str] = []
        # How many engines' lists are still being loaded.
        self._pending = 0
        # While Download All is going: how many voices it's downloading, their names, and
        # which were downloaded before it started.
        self._batch_names: list[str] = []
        self._batch_before: set[str] = set()
        # What each row's button is for now: "download", "remove", "update" or "cancel".
        self._states: list[str] = []
        # How many times the lists were read again because they were forgotten while loading, and whether one failed.
        self._reloads = 0
        self._had_error = False
        # The column the table is sorted by (None for the usual order: language, then name) and the way round.
        self._sort_column: int | None = None
        self._sort_descending = False
        # Raised each time the rows are rebuilt, so a batch left over from an earlier build stops.
        self._build_id = 0
        # The voices each engine's last update check found, to show in bold.
        self._fresh: dict[str, set[str]] = {}
        self._with_update: dict[str, set[str]] = {}
        self._glide_to_update = False
        # The voices with an update the list already glided to.
        self._glided_keys: set[str] = set()
        self._catalog_found.connect(self._on_catalog_found)
        self._progress.connect(self._on_progress)
        self._finished.connect(self._on_finished)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(10)

        header = QHBoxLayout()
        title = QLabel("Download or Add Voices", self)
        title.setStyleSheet("font-size: 14px; font-weight: bold;")
        header.addWidget(title)
        header.addStretch()
        close_button = QPushButton("Close", self)
        close_button.setAccessibleDescription("Close Download or Add Voices")
        close_button.clicked.connect(self.slide_out)
        header.addWidget(close_button)
        layout.addLayout(header)
        layout.addWidget(OfflineNote("No internet connection. Voices can't be downloaded until you are online.", self))

        engine_row = QHBoxLayout()
        engine_row.addWidget(QLabel("List:", self))
        self._engine_combo = QComboBox(self)
        self._engine_combo.setAccessibleName("List")
        self._fill_engines()
        engine_row.addWidget(self._engine_combo)
        engine_row.addSpacing(16)
        engine_row.addWidget(QLabel("Language:", self))
        self._language_combo = QComboBox(self)
        self._language_combo.setAccessibleName("Language")
        self._language_combo.setMinimumWidth(200)
        self._language_combo.currentIndexChanged.connect(self._fill_table)
        engine_row.addWidget(self._language_combo)
        self._folder_button = QPushButton("Open Voices Folder", self)
        self._folder_button.setAccessibleDescription("Open the folder the downloaded voices are kept in")
        self._folder_button.clicked.connect(self._open_folder)
        # Only for an engine whose voices are all small, like Kokoro's.
        self._download_all_button = QPushButton("Download All", self)
        self._download_all_button.setAccessibleDescription("Download every voice of this engine that isn't downloaded yet")
        self._download_all_button.clicked.connect(self._on_download_all)
        engine_row.addWidget(self._download_all_button)
        # Only for an online engine: adds the voices of the language chosen (nothing is downloaded, so it costs nothing).
        self._add_all_button = QPushButton("Add All", self)
        self._add_all_button.setAccessibleDescription("Add every voice in the list that isn't added yet, for the language chosen")
        self._add_all_button.clicked.connect(self._on_add_all)
        engine_row.addWidget(self._add_all_button)
        engine_row.addStretch()
        # At the right end, in line with the Close button above.
        # Under it: the voices that custom voices were made from and that are not downloaded now.
        self._missing_button = QPushButton("List Missing Voices", self)
        self._missing_button.setAccessibleDescription(
            "Show only the voices that your custom voices are made from and that are not downloaded, to download them again"
        )
        self._missing_button.clicked.connect(self._on_missing_clicked)
        self._missing_only = False
        right_buttons = QVBoxLayout()
        right_buttons.addWidget(self._folder_button)
        right_buttons.addWidget(self._missing_button)
        engine_row.addLayout(right_buttons)
        layout.addLayout(engine_row)
        # Right under the engine and language: what is being downloaded, how far, and how many are in Installed Voices now.
        status_row = QHBoxLayout()
        self._status = QLabel("", self)
        self._status.setWordWrap(True)
        status_row.addWidget(self._status, 1)
        self._bar = WaitBar(self, DOWNLOAD_BAR_SIZE, DOWNLOAD_BAR_FILLED)
        self._bar.hide()
        status_row.addWidget(self._bar)
        layout.addLayout(status_row)
        self.focus_widget = self._engine_combo
        # What the last update check found: new voices, and downloaded ones with an update (Update All gets those).
        self._banner = QWidget(self)
        banner_row = QHBoxLayout(self._banner)
        banner_row.setContentsMargins(0, 0, 0, 0)
        self._banner_label = QLabel(self._banner)
        self._banner_label.setStyleSheet(f"font-weight: bold; color: {UPDATE_COLOR};")
        banner_row.addWidget(self._banner_label)
        self._update_all_button = QPushButton("Update All", self._banner)
        self._update_all_button.setAccessibleDescription("Download the newer version of every downloaded voice that has an update")
        self._update_all_button.clicked.connect(self._on_update_all)
        banner_row.addWidget(self._update_all_button)
        banner_row.addStretch()
        self._banner.hide()
        layout.addWidget(self._banner)

        # Narrows the list to voices with these words in their name, language or type.
        self._search = QLineEdit(self)
        self._search.setPlaceholderText("Search languages and voices")
        self._search.setAccessibleName("Search languages and voices")
        self._search.setAccessibleDescription("Show only the voices with these words in their name, language or type")
        self._search.setClearButtonEnabled(True)
        self._search.textChanged.connect(self._on_search_changed)
        layout.addWidget(self._search)
        # Takes the engine's extra wording off a voice's name when the Type column already says it.
        self._simplify = QCheckBox("Show simplified list", self)
        self._simplify.setChecked(True)
        self._simplify.setAccessibleDescription("Leave out the part of a voice's name that the Type column already says")
        self._simplify.toggled.connect(self._fill_table)
        layout.addWidget(self._simplify)
        # Only the voices that update checks found new, the newest first. The ones the last update window listed are in bold.
        self._latest_only = QCheckBox("Show latest voices", self)
        self._latest_only.setAccessibleDescription(
            "Show only the voices that update checks found new, from newest to oldest. The ones from the last update are in bold"
        )
        self._latest_only.toggled.connect(self._fill_table)
        layout.addWidget(self._latest_only)
        # Waits for a pause in typing, since building the list takes a moment.
        self._search_timer = QTimer(self)
        self._search_timer.setSingleShot(True)
        self._search_timer.setInterval(SEARCH_DELAY_MS)
        self._search_timer.timeout.connect(self._fill_table)

        # Shown instead of the list while the engine isn't installed.
        self._missing = QWidget(self)
        missing_row = QHBoxLayout(self._missing)
        missing_row.setContentsMargins(0, 0, 0, 0)
        self._missing_label = QLabel(self._missing)
        self._missing_label.setStyleSheet(ERROR_TEXT_STYLE)
        missing_row.addWidget(self._missing_label)
        self._open_add_ons_button = QPushButton("Open Add-ons", self._missing)
        self._open_add_ons_button.clicked.connect(self._on_open_add_ons)
        missing_row.addWidget(self._open_add_ons_button)
        missing_row.addStretch()
        layout.addWidget(self._missing)

        self._heading = QLabel(self)
        self._heading.setStyleSheet("font-weight: bold;")
        # On the heading's right, above the Manage column: only the voices that are installed.
        heading_row = QHBoxLayout()
        heading_row.addWidget(self._heading)
        heading_row.addStretch()
        # In the middle, only while the table is sorted by a column the user pressed.
        self._reset_sort = QPushButton("Reset Sort", self)
        self._reset_sort.setAccessibleDescription("Put the list back in its usual order")
        self._reset_sort.clicked.connect(self._on_reset_sort)
        self._reset_sort.hide()
        heading_row.addWidget(self._reset_sort)
        heading_row.addStretch()
        self._installed_only = QCheckBox("Show only installed", self)
        self._installed_only.setAccessibleDescription("Show only the voices that are downloaded or added")
        self._installed_only.toggled.connect(self._fill_table)
        heading_row.addWidget(self._installed_only)
        layout.addLayout(heading_row)

        self._table = QTableWidget(0, 6, self)
        self._table.setTabKeyNavigation(False)  # Tab leaves the table (the arrow keys move inside it); it does not walk every cell.
        header_view = self._table.horizontalHeader()
        header_view.setStyleSheet(TABLE_HEADER_STYLE)
        # Every column can be dragged wider or narrower by its header edge (letting the table measure every row for its
        # widest text is slow); the Type column takes what is left.
        header_view.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        header_view.setSectionResizeMode(PLAY, QHeaderView.ResizeMode.Fixed)
        header_view.setSectionResizeMode(ACTION, QHeaderView.ResizeMode.Fixed)
        header_view.setSectionResizeMode(QUALITY, QHeaderView.ResizeMode.Stretch)
        header_view.setStretchLastSection(False)
        # Pressing Voice, Language or Size sorts by it (and again, the other way round).
        header_view.setSectionsClickable(True)
        header_view.sectionClicked.connect(self._on_header_clicked)
        self._set_column_widths([])
        self._table.verticalScrollBar().valueChanged.connect(lambda _value: self._ensure_buttons())
        self._table.verticalHeader().hide()
        self._table.verticalHeader().setDefaultSectionSize(ROW_HEIGHT)
        self._table.setWordWrap(False)
        self._table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self._table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self._table.setAccessibleName("Voices to download")
        self._tooltips = DelayedToolTips(self._table)  # The hints wait a moment, so they don't pop up over every row.
        self._table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self._table.customContextMenuRequested.connect(self._on_table_menu)
        self._table.setItemDelegate(KeepTextColorDelegate(self._table))
        layout.addWidget(self._table, 1)

        buttons = QHBoxLayout()
        self._quality_note = QLabel(self)
        self._quality_note.setStyleSheet(SECONDARY_TEXT_STYLE)
        self._quality_note.setWordWrap(True)
        buttons.addWidget(self._quality_note, 1)
        layout.addLayout(buttons)


        self._engine_combo.currentIndexChanged.connect(self._on_engine_changed)
        self._show_engine_texts()

    @property
    def _engine_id(self) -> str:
        # With no engine installed nothing is chosen: the first one stands in, and the panel says none is set up.
        return self._engine_combo.currentData() or next(iter(ENGINES))

    @property
    def _engine(self) -> _Engine:
        return ENGINES[self._engine_id]

    def panel_width(self, page_width: int) -> int:
        return min(page_width, max(MIN_WIDTH, page_width * 7 // 10))

    def forget_catalog(self) -> None:
        """The list of voices was refreshed: read it again the next time the panel opens."""
        self._catalogs.clear()

    def slide_in(self, installed_only: bool = False, engine_id: str | None = None) -> None:
        """Opens the panel. engine_id: the engine to show (when it is one that is set up), instead of the one shown last."""
        self._reloads = 0
        # Opened to get to the voices with an update: the list glides to the first one when it is built.
        self._glide_to_update = installed_only
        if installed_only:
            self._installed_only.blockSignals(True)
            self._installed_only.setChecked(True)
            self._installed_only.blockSignals(False)
        # After an update that found new voices, the newest are shown first.
        if any(voice_news.fresh(engine_id) for engine_id in ENGINES if engine_id != ALL_ENGINES):
            self._latest_only.blockSignals(True)
            self._latest_only.setChecked(True)
            self._latest_only.blockSignals(False)
        # Only the engines that are installed (or set up) are offered.
        changed = self._fill_engines()
        wanted = self._engine_combo.findData(engine_id) if engine_id else -1
        if wanted >= 0 and wanted != self._engine_combo.currentIndex():
            self._engine_combo.blockSignals(True)
            self._engine_combo.setCurrentIndex(wanted)
            self._engine_combo.blockSignals(False)
            changed = True
        if changed:
            self._on_engine_changed()
        else:
            self._refresh_state()
        super().slide_in()
        # The list may be taller now than when its buttons were made.
        QTimer.singleShot(SLIDE_MS + 60, self._ensure_buttons)

    def refresh_engines(self) -> None:
        """An add-on or an online voice service was turned on or off while this panel is open (it may be left open while another tab
        is used): the List dropdown is made again now. Closed, opening it does the same. Not while a list loads or a voice downloads."""
        if self.isHidden() or self._loading or self._busy_key is not None:
            return
        if self._fill_engines():
            self._on_engine_changed()
        else:
            self._refresh_state()

    def _fill_engines(self) -> bool:
        """Lists the engines that are installed. True if the one chosen is another than before."""
        before = self._engine_combo.currentData()
        self._engine_combo.blockSignals(True)
        self._engine_combo.clear()
        if _any_engine_installed():
            self._engine_combo.addItem(ENGINES[ALL_ENGINES].label, ALL_ENGINES)
        for engine_id, engine in ENGINES.items():
            if engine_id != ALL_ENGINES and engine.is_installed():
                self._engine_combo.addItem(engine.label, engine_id)
        self._engine_combo.setCurrentIndex(max(self._engine_combo.findData(before), 0) if self._engine_combo.count() else -1)
        self._engine_combo.blockSignals(False)
        return self._engine_combo.currentData() != before

    # -- the list -------------------------------------------------------------------------

    def _show_engine_texts(self) -> None:
        """The words that depend on the engine: the heading, the Quality column's title, the note."""
        engine = self._engine
        self._heading.setText(f"{engine.label} Voices")
        self._table.setHorizontalHeaderLabels(["Voice", "Language", "Size", engine.quality_header, "", "Manage"])
        self._table.verticalHeader().setDefaultSectionSize(ROW_HEIGHT_TWO_LINES if self._engine_id == ALL_ENGINES else ROW_HEIGHT)
        self._quality_note.setText(engine.note)
        # An online engine's note is about the text going over the internet and what it costs, so it stands out.
        self._quality_note.setStyleSheet(WARNING_TEXT_STYLE if engine.online else SECONDARY_TEXT_STYLE)
        if self._engine_combo.count() == 0:
            self._missing_label.setText("No voice engine is set up yet. Set one up in Add-ons first.")
        else:
            self._missing_label.setText(engine.missing_text or f"{engine.label} isn't installed. Install it in Add-ons first.")
        # Voices that speak over the internet have no size, so there is no column for it.
        self._table.setColumnHidden(SIZE, engine.online)
        if self._engine_id == ALL_ENGINES:
            self._heading.setText("All Voices")
        self._open_add_ons_button.setAccessibleDescription(
            f"Go to the Add-ons tab, where {engine.label} is installed"
        )

    def _missing_keys(self) -> dict[str, set[str]]:
        """For each engine, the keys of the voices that custom voices are made from and that are not downloaded."""
        missing: dict[str, set[str]] = {}
        for made in voice_library.custom_voices:
            engine = ENGINES.get(made.engine)
            if engine is None or made.engine == ALL_ENGINES or made.mix_file:
                continue  # Windows voices and imported mixes can't be downloaded here.
            have = engine.downloaded()
            needed = {key for key in (made.base, made.blend_with) if key and key not in have}
            if needed:
                missing.setdefault(made.engine, set()).update(needed)
        return missing

    def _on_table_menu(self, position) -> None:
        """Right-click on a voice that is downloaded (or added): the page shows what can be done with it."""
        row = self._table.rowAt(position.y())
        if not 0 <= row < len(self._shown):
            return
        voice, engine_id = self._shown[row], self._shown_engines[row]
        if voice.key in ENGINES[engine_id].downloaded():
            self.voice_menu_requested.emit(engine_id, voice.key, self._table.viewport().mapToGlobal(position))

    def _on_missing_clicked(self) -> None:
        """Shows only the missing voices, or (pressed again) every voice."""
        if self._missing_only:
            self._set_missing_only(False)
            return
        count = sum(len(keys) for keys in self._missing_keys().values())
        if count == 0:
            QMessageBox.information(self, "Download or Add Voices", f"{bold('No voices are missing.')}<br>Every voice your custom voices need is downloaded.")
            return
        self._set_missing_only(True)
        self._announce(f"{count} missing voice{'' if count == 1 else 's'}")

    def _set_missing_only(self, on: bool) -> None:
        self._missing_only = on
        self._missing_button.setText("Show All Voices" if on else "List Missing Voices")
        if on:
            # Voices that are not downloaded can't also be the installed ones.
            self._installed_only.blockSignals(True)
            self._installed_only.setChecked(False)
            self._installed_only.blockSignals(False)
        self._fill_table()

    def _on_engine_changed(self) -> None:
        self._missing_only = False
        self._missing_button.setText("List Missing Voices")
        self._show_engine_texts()
        self._language_combo.blockSignals(True)
        self._language_combo.clear()
        self._language_combo.blockSignals(False)
        self._search.blockSignals(True)
        self._search.clear()
        self._search.blockSignals(False)
        self._build_id += 1
        self._table.setRowCount(0)
        self._shown = []
        self._shown_engines = []
        self._show_listen_column()
        self._states = []
        self._refresh_state()
        if self._catalogs_ready():
            self._show_catalog([voice for _, voice in self._catalog_pairs()])

    def _refresh_state(self) -> None:
        engine = self._engine
        installed = engine.is_installed() and self._engine_combo.count() > 0
        self._missing.setVisible(not installed)
        for widget in (
            self._heading,
            self._installed_only,
            self._table,
            self._language_combo,
            self._quality_note,
        ):
            widget.setVisible(installed)
        self._reset_sort.setVisible(installed and self._sort_column is not None)
        self._download_all_button.setVisible(installed and engine.download_all)
        self._add_all_button.setVisible(installed and engine.online)
        self._search.setVisible(installed)
        if installed and not self._catalogs_ready() and not self._loading:
            self._load_catalog()
        # The rows are already there; only what the buttons say may have changed.
        self._update_buttons()

    def _update_engine_combo(self) -> None:
        """The engine can't be changed while a list loads or a voice downloads."""
        self._engine_combo.setEnabled(not self._loading and self._busy_key is None)

    def _wanted_engines(self) -> list[str]:
        """The engines whose lists the panel needs now: the one chosen, or every installed one."""
        if self._engine_id == ALL_ENGINES:
            return [engine_id for engine_id, engine in ENGINES.items() if engine_id != ALL_ENGINES and engine.is_installed()]
        return [self._engine_id]

    def _catalogs_ready(self) -> bool:
        return all(engine_id in self._catalogs for engine_id in self._wanted_engines())

    def _catalog_pairs(self) -> list[tuple[str, object]]:
        """Every voice on offer now with its engine."""
        return [(engine_id, voice) for engine_id in self._wanted_engines() for voice in self._catalogs.get(engine_id, [])]

    def _load_catalog(self) -> None:
        if self._loading:
            return
        missing = [engine_id for engine_id in self._wanted_engines() if engine_id not in self._catalogs]
        if not missing:
            return
        self._loading = True
        self._had_error = False
        self._pending = len(missing)
        self._update_engine_combo()
        self._show_status("Loading the list of voices...")

        def work() -> None:
            for engine_id in missing:
                try:
                    found = ENGINES[engine_id].catalog()
                except OSError as error:
                    self._catalog_found.emit(engine_id, None, str(error))
                    continue
                self._catalog_found.emit(engine_id, found, "")

        threading.Thread(target=work, daemon=True).start()

    def _on_catalog_found(self, engine_id: str, found, error: str) -> None:
        self._pending = max(self._pending - 1, 0)
        if found is None:
            self._had_error = True
            self._show_status(f"{ENGINES[engine_id].label}: {error}")
            # Skipped in All Engines: what could be loaded is shown. A single engine shows nothing.
            self._catalogs.setdefault(engine_id, []) if self._engine_id == ALL_ENGINES else None
        else:
            self._catalogs[engine_id] = found
        if self._pending > 0:
            return
        self._loading = False
        self._update_engine_combo()
        if self._catalogs_ready():
            self._show_catalog([voice for _, voice in self._catalog_pairs()])
        elif self._reloads < 2 and not self._had_error:
            # The lists were forgotten while they were being read (the update check at start does that): read them again
            # instead of leaving the table empty.
            self._reloads += 1
            self._load_catalog()

    def _show_catalog(self, found: list) -> None:
        languages = sorted({voice.language_name for voice in found})
        chosen = self._language_combo.currentText()
        self._language_combo.blockSignals(True)
        self._language_combo.clear()
        self._language_combo.addItem(ALL_LANGUAGES)
        self._language_combo.addItems(languages)
        index = self._language_combo.findText(chosen)
        self._language_combo.setCurrentIndex(max(index, 0))
        self._language_combo.blockSignals(False)
        self._set_column_widths(languages)
        # Building the rows takes a moment, so not while the panel is still sliding in.
        if self.is_sliding():
            QTimer.singleShot(SLIDE_MS + 40, self._finish_loading)
        else:
            self._finish_loading()

    def _finish_loading(self) -> None:
        self._show_status("")
        self._fill_table()

    def _set_column_widths(self, languages: list[str]) -> None:
        metrics = self._table.fontMetrics()
        padding = 28
        header_view = self._table.horizontalHeader()
        header_view.resizeSection(
            LANGUAGE, min(max((metrics.horizontalAdvance(name) for name in languages), default=100), 130) + padding
        )
        header_view.resizeSection(VOICE, 150)
        header_view.resizeSection(SIZE, metrics.horizontalAdvance("000.0 MB") + padding)
        engine = self._engine
        if self._engine_id == ALL_ENGINES:
            qualities = [ENGINES[engine_id].label for engine_id in self._wanted_engines()]
        else:
            qualities = [engine.quality_text(voice) for voice in self._catalogs.get(self._engine_id, [])] if engine.online else []
        header_view.resizeSection(
            QUALITY, max([metrics.horizontalAdvance("extra low"), *(metrics.horizontalAdvance(text) for text in qualities)]) + padding
        )
        # As narrow as the Listen column in the voice list: a button is 75 pixels or more by itself, far more than the small ▶ needs.
        header_view.resizeSection(PLAY, metrics.horizontalAdvance("Listen") + 14)
        header_view.resizeSection(
            ACTION, max(QPushButton(text).sizeHint().width() for text in ("Download", "Remove", "Cancel")) + 12
        )

    def _shown_name(self, voice) -> str:
        """A voice's name; in the simplified list without its kind in front ("Chirp 3 HD Achernar" is "Achernar"),
        which the Type column says already. A name that would shrink to one letter stays whole."""
        kind = getattr(voice, "kind", "")
        if self._simplify.isChecked() and kind and voice.name.startswith(kind + " "):
            rest = voice.name[len(kind) + 1 :]
            if len(rest) > 1:
                return rest
        return voice.name

    def _on_search_changed(self) -> None:
        self._search_timer.start()

    def _searchable(self, engine_id: str, voice) -> str:
        """What a search looks in: the voice's name, language and type (and its engine), in small letters."""
        engine = ENGINES[engine_id]
        return f"{voice.name} {voice.language_name} {engine.quality_text(voice)} {engine.label}".lower()

    def _sort_key(self, pair) -> tuple:
        voice = pair[1]
        if self._sort_column == VOICE:
            return (voice.name.lower(), voice.language_name, voice.quality)
        if self._sort_column == SIZE:
            return (voice.size, voice.name.lower(), voice.language_name)
        return (voice.language_name, voice.name.lower(), voice.quality)

    def _on_header_clicked(self, column: int) -> None:
        """Voice, Language or Size was pressed: sorted by it, and the other way round when pressed again."""
        if column not in (VOICE, LANGUAGE, SIZE):
            return
        self._sort_descending = self._sort_column == column and not self._sort_descending
        self._sort_column = column
        header = self._table.horizontalHeader()
        header.setSortIndicator(column, Qt.SortOrder.DescendingOrder if self._sort_descending else Qt.SortOrder.AscendingOrder)
        header.setSortIndicatorShown(True)
        self._reset_sort.show()
        name = self._table.horizontalHeaderItem(column).text()
        if column == SIZE:
            way = "largest first" if self._sort_descending else "smallest first"
        else:
            way = "Z to A" if self._sort_descending else "A to Z"
        QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, f"Sorted by {name}, {way}"))
        self._fill_table()

    def _on_reset_sort(self) -> None:
        """Back to the usual order. The button hides itself, so the focus goes to the table first (a focused control
        that is hidden hands focus to the sidebar, which switches page)."""
        self._table.setFocus()
        self._sort_column = None
        self._sort_descending = False
        self._table.horizontalHeader().setSortIndicatorShown(False)
        self._reset_sort.hide()
        QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, "Sort reset"))
        self._fill_table()

    def _show_listen_column(self) -> None:
        """The Listen column (▶) is only for online voices, which can be heard before they are added. With none of
        them in the list the column would be empty, so it is left out."""
        self._table.setColumnHidden(PLAY, not any(ENGINES[engine_id].online for engine_id in self._shown_engines))
        # The simplified list shortens the names of online voices, so it is only offered where there are some.
        self._simplify.setVisible(any(ENGINES[engine_id].online for engine_id in self._wanted_engines()))

    def _fill_table(self) -> None:
        if not self._catalogs_ready() or not self._engine.is_installed():
            self._table.setRowCount(0)
            self._shown = []
            self._shown_engines = []
            self._show_listen_column()
            self._states = []
            return
        language = self._language_combo.currentText()
        words = self._search.text().lower().split()
        have = (
            {engine_id: ENGINES[engine_id].downloaded() for engine_id in self._wanted_engines()}
            if self._installed_only.isChecked()
            else None
        )
        missing = self._missing_keys() if self._missing_only else None
        # Latest voices: only those an update check found, in the order they were found (newest first) unless a column is sorted.
        newest = {engine_id: voice_news.latest(engine_id) for engine_id in self._wanted_engines()}
        has_latest = any(newest.values())
        self._latest_only.setVisible(has_latest)
        latest_only = self._latest_only.isChecked() and has_latest
        chosen = sorted(
            (
                (engine_id, voice)
                for engine_id, voice in self._catalog_pairs()
                if (have is None or voice.key in have[engine_id])
                and (missing is None or voice.key in missing.get(engine_id, ()))
                and (not latest_only or voice.key in newest[engine_id])
                and language in (ALL_LANGUAGES, "", voice.language_name)
                and all(word in self._searchable(engine_id, voice) for word in words)
            ),
            key=self._sort_key,
            reverse=self._sort_column is not None and self._sort_descending,
        )
        if latest_only and self._sort_column is None:
            chosen.sort(key=lambda pair: newest[pair[0]].index(pair[1].key))
        self._fresh = {engine_id: voice_news.fresh(engine_id) for engine_id in newest}
        self._with_update = {engine_id: ENGINES[engine_id].updates() for engine_id in newest}
        self._refresh_banner()
        self._shown = [voice for _, voice in chosen]
        self._shown_engines = [engine_id for engine_id, _ in chosen]
        self._show_listen_column()
        # Emptied first, so no button of the old list is kept (with its old words) on a row of the new one.
        self._table.setRowCount(0)
        self._table.setRowCount(len(self._shown))
        self._states = [""] * len(self._shown)
        self._build_id += 1
        self._build_rows(self._build_id, 0)

    def _build_rows(self, build_id: int, start: int) -> None:
        """Fills in one batch of rows, then goes on with the next batch."""
        if build_id != self._build_id:
            return  # The list was rebuilt (another language) in the meantime.
        end = min(start + ROWS_PER_BATCH, len(self._shown))
        for row in range(start, end):
            voice = self._shown[row]
            engine = ENGINES[self._shown_engines[row]]
            quality = engine.quality_text(voice)
            # In All Engines the Type column says which engine the voice is from, with its quality under it.
            type_text = f"{engine.label}\n{quality}" if self._engine_id == ALL_ENGINES else quality
            # Hovering over any part of a row shows all of it, where a long name was cut short.
            hover = f"{voice.name}, {voice.language_name}, {engine.label}, {quality}"
            for column, text in (
                (VOICE, self._shown_name(voice)),
                (LANGUAGE, voice.language_name),
                (SIZE, "Online" if engine.online else _format_size(voice.size)),
                (QUALITY, type_text),
            ):
                item = QTableWidgetItem(text)
                item.setToolTip(hover)
                engine_id = self._shown_engines[row]
                # Bold: a downloaded voice that has an update (all its columns), or one that is new in the last update (its name).
                if voice.key in self._with_update.get(engine_id, ()) or (column == VOICE and voice.key in self._fresh.get(engine_id, ())):
                    bold_font = QFont(item.font())
                    bold_font.setBold(True)
                    item.setFont(bold_font)  # New in the last update.
                self._table.setItem(row, column, item)
        if end < len(self._shown):
            # A long list takes a moment: until it's all there, the rows that aren't have no buttons yet.
            self._status.setText(f"Building the list... {end} of {len(self._shown)}")
            QTimer.singleShot(0, lambda: self._build_rows(build_id, end))
        else:
            if self._status.text().startswith("Building the list"):
                self._status.setText("")
            self._ensure_buttons()
            if self._glide_to_update:
                self._glide_to_update = False
                QTimer.singleShot(SCROLL_DELAY_MS, self._glide_to_first_update)

    def _ensure_buttons(self) -> None:
        """Makes the buttons for the rows in view (and some above and below). A list of thousands of voices with a
        button on each row would be slow to open, so the others get theirs when they are scrolled to."""
        count = len(self._shown)
        if count == 0:
            return
        first = max(self._table.rowAt(0), 0)
        last = self._table.rowAt(self._table.viewport().height())
        last = first + 40 if last < 0 else last
        made = False
        for row in range(max(first - BUTTON_MARGIN, 0), min(last + BUTTON_MARGIN, count - 1) + 1):
            if self._table.cellWidget(row, ACTION) is None:
                self._make_buttons(row)
                made = True
        if made:
            self._update_buttons()

    def _make_buttons(self, row: int) -> None:
        voice = self._shown[row]
        engine_id = self._shown_engines[row]
        if ENGINES[engine_id].online:
            # An online voice needs no download, so it can be heard before it is added.
            play = QPushButton("▶", self._table)
            play.setToolTip("Listen")
            play.setAccessibleName(f"Listen to {voice.name}")
            play.clicked.connect(
                lambda _checked=False, engine_id=engine_id, voice=voice: self.play_requested.emit(
                    engine_id, voice.key, voice.name
                )
            )
            self._table.setCellWidget(row, PLAY, play)
        button = QPushButton(self._table)
        button.clicked.connect(lambda _checked=False, row=row: self._on_action(row))
        self._table.setCellWidget(row, ACTION, button)

    def _update_buttons(self) -> None:
        """Each row's button says what it does now: Download, Remove (for a voice that's
        downloaded), Update (for one with a newer version) or Cancel (for the one
        downloading). Only a button whose job changed is touched, so this is quick."""
        # What each engine in the list has downloaded, and what has a newer version.
        downloaded = {engine_id: ENGINES[engine_id].downloaded() for engine_id in set(self._shown_engines)}
        updates = {engine_id: ENGINES[engine_id].updates() for engine_id in set(self._shown_engines)}
        batch = self._busy_key == ALL_VOICES
        self._download_all_button.setText("Cancel" if batch else "Download All")
        self._download_all_button.setEnabled(batch or self._busy_key is None)
        self._add_all_button.setEnabled(self._busy_key is None and bool(self._shown))
        for row, voice in enumerate(self._shown):
            engine_id = self._shown_engines[row]
            row_engine = ENGINES[engine_id]
            if self._busy_key == voice.key:
                state = "cancel"
            elif voice.key in downloaded[engine_id] and voice.key in updates[engine_id]:
                state = "update"
            elif voice.key in downloaded[engine_id]:
                state = "remove"
            else:
                state = "download"
            button = self._table.cellWidget(row, ACTION)
            if button is None:
                continue  # Not built yet; it gets its state when its batch is built.
            enabled = state == "cancel" or self._busy_key is None
            if self._states[row] != state:
                self._states[row] = state
                label = "Add" if state == "download" and row_engine.online else state.capitalize()
                button.setText(label)
                button.setStyleSheet(DANGER_BUTTON_STYLE if state == "remove" else "")
                button.setAccessibleName(f"{label} {voice.name} ({voice.quality}, {voice.language_name}, {row_engine.label})")
            if button.isEnabled() != enabled:
                button.setEnabled(enabled)

    def _on_action(self, row: int) -> None:
        voice = self._shown[row]
        engine = ENGINES[self._shown_engines[row]]
        state = self._states[row]
        if state == "cancel":
            self._cancel.set()
        elif state == "remove":
            self._on_remove(voice, engine)
        else:
            self._start_download(voice, engine)  # Download, or Update: the same files again.

    def _on_download_all(self) -> None:
        """Asks, listing how many voices there are in each language, then downloads
        every voice that isn't downloaded yet, one after the other. While it's going the
        same button cancels it."""
        if self._busy_key == ALL_VOICES:
            self._cancel.set()
            return
        engine = self._engine
        catalog = self._catalogs.get(self._engine_id) or []
        have = engine.downloaded()
        missing = [voice for voice in catalog if voice.key not in have]
        if not missing:
            QMessageBox.information(self, "Download or Add Voices", f"All {engine.label} voices are downloaded already.")
            return
        per_language = Counter(voice.language_name for voice in missing)
        lines = "\n".join(f"{language}: {count}" for language, count in sorted(per_language.items()))
        total = sum(voice.size for voice in missing)
        word = "more voices" if have else "voices"
        box = QMessageBox(
            QMessageBox.Icon.Question,
            "Download or Add Voices",
            f"Are you sure you want to download {len(missing)} {word}?\n\n{lines}\n\nTotal size: {_format_size(total)}",
            parent=self,
        )
        download = box.addButton("Download", QMessageBox.ButtonRole.AcceptRole)
        cancel = box.addButton(QMessageBox.StandardButton.Cancel)
        box.setDefaultButton(cancel)
        box.exec()
        if box.clickedButton() is download:
            self._start_download_all(missing)

    def _on_add_all(self) -> None:
        """Adds every voice in the list now (the language chosen, and what the search leaves) that isn't added yet, after asking."""
        engine = self._engine
        language = self._language_combo.currentText()
        if language in (ALL_LANGUAGES, ""):
            QMessageBox.information(self, "Download or Add Voices", "Pick a language first, so only the voices of that language are added.")
            return
        have = engine.downloaded()
        voices = [voice for voice in self._shown if voice.key not in have]
        if not voices:
            QMessageBox.information(self, "Download or Add Voices", "Every voice in the list is added already.")
            return
        answer = QMessageBox.question(
            self,
            "Download or Add Voices",
            f"Add {len(voices)} {language} voice{'s' if len(voices) != 1 else ''} from {engine.label}?\n\n"
            "Adding costs nothing: a voice only uses its free amount (or costs money) when it reads.",
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        for voice in voices:
            engine.install(voice, None, None)
        self._show_status(f"{len(voices)} voice{'s' if len(voices) != 1 else ''} added. They're in Voice Manager now.")
        self.voices_changed.emit()
        self._update_buttons()

    def _glide_to_first_update(self) -> None:
        """Scrolls (a short glide) so the first voice with an update is at the top, when it is out of sight in a long list."""
        row = next(
            (row for row, voice in enumerate(self._shown) if voice.key in self._with_update.get(self._shown_engines[row], ())), None
        )
        # Only the first time for these updates (later visits just open), and again when there are other voices to update.
        waiting = {key for updates in self._with_update.values() for key in updates}
        self._glided_keys &= waiting
        if row is None or self._shown[row].key in self._glided_keys:
            return
        self._glided_keys |= waiting
        bar = self._table.verticalScrollBar()
        target = min(bar.maximum(), self._table.verticalHeader().sectionPosition(row))
        if target == bar.value():
            return
        self._glide = QPropertyAnimation(bar, b"value", self)
        self._glide.setDuration(SCROLL_GLIDE_MS)
        self._glide.setStartValue(bar.value())
        self._glide.setEndValue(target)
        self._glide.setEasingCurve(QEasingCurve.Type.InOutCubic)
        self._glide.start()
        self._glide.finished.connect(self._ensure_buttons)

    def _refresh_banner(self) -> None:
        """The line under the engine and language: how many new voices and how many downloaded voices have an update."""
        engines = [engine_id for engine_id in self._wanted_engines()]
        new = sum(len(voice_news.fresh(engine_id)) for engine_id in engines)
        updates = sum(len(ENGINES[engine_id].updates()) for engine_id in engines)
        parts = []
        if new:
            parts.append(f"{new} new voice{'s' if new != 1 else ''}")
        if updates:
            parts.append(f"{updates} downloaded voice{'s' if updates != 1 else ''} with an update")
        self._banner_label.setText(", ".join(parts))
        self._update_all_button.setVisible(bool(updates))
        self._banner.setVisible(bool(parts) and self._engine.is_installed())

    def _on_update_all(self) -> None:
        """Downloads the newer version of every downloaded voice that has one, one after the other (in the engines shown)."""
        if self._busy_key is not None:
            return
        pairs = []
        for engine_id in self._wanted_engines():
            have_update = ENGINES[engine_id].updates()
            pairs += [(ENGINES[engine_id], voice) for voice in self._catalogs.get(engine_id, []) if voice.key in have_update]
        if pairs:
            self._start_download_all([voice for _, voice in pairs], [engine.install for engine, _ in pairs])

    def _start_download_all(self, voices: list, installers: list | None = None) -> None:
        self._busy_key = ALL_VOICES
        self._batch_names = [voice.name for voice in voices]
        self._batch_before = self._engine.downloaded()
        self._update_engine_combo()
        self._cancel.clear()
        self._bar.set_fraction(0.0)
        self._bar.show()
        self._show_status(f"Downloading {len(voices)} voices (0%)...")
        self._announce(f"Downloading {len(voices)} voices")
        self._update_buttons()
        installers = installers or [self._engine.install] * len(voices)
        total = len(voices)

        def work() -> None:
            for number, (voice, install) in enumerate(zip(voices, installers)):
                try:
                    install(voice, lambda fraction, number=number: self._progress.emit((number + fraction) / total), self._cancel.is_set)
                except addon_service.Cancelled:
                    self._finished.emit("Cancelled.")
                    return
                except (OSError, ValueError) as error:
                    self._finished.emit(f"Couldn't finish downloading {voice.name}: {error}")
                    return
            self._finished.emit("")

        threading.Thread(target=work, daemon=True).start()

    def _start_download(self, voice, engine: _Engine) -> None:
        if engine.online:
            # Nothing to download: the voice is only added to the list.
            engine.install(voice, None, None)
            self._show_status(f"{voice.name} is added. It's in Installed Voices now.")
            self.voices_changed.emit()
            self._update_buttons()
            return
        self._busy_key = voice.key
        self._update_engine_combo()
        self._cancel.clear()
        self._bar.set_fraction(0.0)
        self._bar.show()
        self._show_status(f"Downloading {voice.name} (0%)...")
        self._announce(f"Downloading {voice.name}")
        self._update_buttons()
        install = engine.install

        def work() -> None:
            try:
                install(voice, self._progress.emit, self._cancel.is_set)
            except addon_service.Cancelled:
                self._finished.emit("Cancelled.")
                return
            except (OSError, ValueError) as error:
                self._finished.emit(f"Couldn't finish downloading {voice.name}: {error}")
                return
            self._finished.emit("")

        threading.Thread(target=work, daemon=True).start()

    def _on_progress(self, fraction: float) -> None:
        if self._busy_key is None:
            return
        self._bar.set_fraction(fraction)
        if self._busy_key == ALL_VOICES:
            total = len(self._batch_names)
            number = min(int(fraction * total), total - 1)
            self._show_status(
                f"Downloading {self._batch_names[number]}, voice {number + 1} of {total} ({round(fraction * 100)}%)...",
                announce=False,
            )
            return
        name = next((voice.name for voice in self._shown if voice.key == self._busy_key), "the voice")
        self._show_status(f"Downloading {name} ({round(fraction * 100)}%)...", announce=False)

    def _on_finished(self, error: str) -> None:
        key = self._busy_key
        self._busy_key = None
        self._update_engine_combo()
        self._bar.hide()
        if key == ALL_VOICES:
            # Whatever was downloaded before it stopped (or all of it) is there to use.
            count = len(self._engine.downloaded() - self._batch_before)
            self._show_status(error if error and error != "Cancelled." else "")
            if not error:
                self._show_status(f"{count} voices are downloaded. They're in Installed Voices now.")
            elif error == "Cancelled." and count:
                self._show_status(f"Cancelled. {count} voices were downloaded.")
            if count:
                self.voices_changed.emit()
            self._update_buttons()
            self._refresh_banner()
            return
        name = next((voice.name for voice in self._shown if voice.key == key), "The voice")
        if error:
            self._show_status("" if error == "Cancelled." else error)
        else:
            self._show_status(f"{name} is downloaded. It's in Installed Voices now.")
            self.voices_changed.emit()
        self._update_buttons()
        self._refresh_banner()

    def _on_remove(self, voice, engine: _Engine) -> None:
        stops = engine.remove_warning(voice)
        again = "add it again" if engine.online else "download it again"
        # The question first, then the note, then what else it affects: the key words in bold, the voices as a list.
        text = (
            f"Remove {bold(voice.name)} ({html.escape(str(voice.quality))}, {html.escape(voice.language_name)})?"
            f"<br>You can {again} later."
        )
        if stops:
            text += (
                f"<br><br>{bold('Custom voices made from it will stop working:')}{bullets(stops)}"
                "They are kept, and work again when you download this voice again."
            )
        answer = QMessageBox.question(self, "Download or Add Voices", text)
        if answer != QMessageBox.StandardButton.Yes:
            return
        try:
            engine.delete(voice.key)
        except OSError:
            self._show_status("Couldn't delete the files. Close anything using them and try again.")
            return
        self._announce(f"Removed {voice.name}")
        self.voices_changed.emit()
        self._update_buttons()

    def _on_open_add_ons(self) -> None:
        self.slide_out()
        self.open_add_ons_requested.emit()

    def _open_folder(self) -> None:
        # The engine's own folder, or (All, and the online engines, which keep nothing) the one that holds them all.
        folders.open_folder(self._engine.folder() or os.path.dirname(piper_service.VOICES_DIR))

    def _show_status(self, text: str, announce: bool = True) -> None:
        self._status.setText(text)
        if announce and text:
            self._announce(text)

    def _announce(self, text: str) -> None:
        QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, text))

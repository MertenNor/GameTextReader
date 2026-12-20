"""Add-ons: the page for installing, updating and removing optional engines.
The page only shows and asks; downloading, unpacking and removing happen in
services/addons/addon_service.py."""
import html
import re
import logging
import os
import threading
from collections.abc import Callable
from dataclasses import dataclass

from PySide6.QtCore import QEasingCurve, QPoint, QPropertyAnimation, QSize, QTimer, Qt, QUrl, Signal
from PySide6.QtGui import QGuiApplication, QAccessible, QAccessibleAnnouncementEvent, QDesktopServices, QIcon, QPixmap
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QCheckBox,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QTabBar,
    QVBoxLayout,
    QWidget,
)

from services.addons import addon_icons, addon_service
from services.system import connectivity
from services.addons import tried_reports, usage_reminders
from services.ocr import ocr_service, online_ocr, tesseract_service
from services.speech import online_voices
from services.translation import online_translators
from services.translation import translation_service
from services.ocr.ocr_preferences import OcrPreferences
from services.system.app_settings_service import AppSettings
from services.addons.addon_service import AddonSource, Release
from ui.addons.addon_parts import AddonParts
from ui.constants import (
    DANGER_BUTTON_STYLE,
    ERROR_COLOR,
    ERROR_TEXT_STYLE,
    PILL_STYLE,
    SCROLL_DELAY_MS,
    SCROLL_GLIDE_MS,
    SECONDARY_TEXT_STYLE,
    SUCCESS_COLOR,
    UPDATE_COLOR,
    SUCCESS_TEXT_STYLE,
    WARNING_COLOR,
    WARNING_TEXT_STYLE,
)
from ui.widgets.elided_label import ElidedLabel
from ui.widgets.locked_notice import DisabledCover
from ui.addons.ocr_engine_settings import OcrEngineSettings
from ui.addons.translator_use import TranslatorUse
from ui.addons.ocr_language_packs_panel import OcrLanguagePacksPanel
from ui.addons.online_setup_panel import OnlineSetup, page_label
from ui.widgets.slide_panel import SlidePanel
from ui.widgets.sizes import format_size
from ui.addons.manage_addons_dialog import ManageAddonsDialog
from ui.voices.voice_engine_settings_panel import VoiceEngineSettings
from ui.widgets.wait_bar import DOWNLOAD_BAR_FILLED, WaitBar



@dataclass(frozen=True)
class TileState:
    """What a tile shows about its add-on or service."""

    # The words under the name: "Installed", "Not installed", "Enabled", "Update available"...
    status: str
    # "on", "update", "busy", "error" or "off": picks the colored edge.
    level: str
    # Whether it is set up (installed or enabled): the button then says Settings, and it sorts first.
    set_up: bool
    # The bar between the name and the button, as a percent, or None for no bar. It is the download
    # progress while installing, and the usage count for an online service.
    bar: int | None = None
    bar_color: str = "#2e9e4f"
    # The bar in words, for screen readers.
    bar_text: str = ""
    # At the bottom left of the tile: how much room an add-on takes, like "333.2 MB".
    detail: str = ""


def _version_is_number(version: str) -> bool:
    return bool(re.fullmatch(r"\d+(\.\d+)*", version or ""))


def _version_is_newer(version: str, than: str) -> bool:
    """Whether a version like "4.8.5" is newer than another (false when either isn't a plain number)."""
    if not (_version_is_number(version) and _version_is_number(than)):
        return False
    return addon_service.version_numbers(version) > addon_service.version_numbers(than)


def _format_size(size: int) -> str:
    return format_size(size)


class AddonCard(QFrame):
    """One add-on: its state, a version picker, and Install / Update / Uninstall."""

    # Add-on was installed, updated or uninstalled.
    changed = Signal()
    # The releases found (or None) and an error message (or "").
    _releases_found = Signal(object, str)
    # The older versions of a library add-on (a list of version names), found while checking for updates.
    _previous_found = Signal(object)
    _progress = Signal(float)
    # "" or an error message.
    _finished = Signal(str)
    # A check for newer versions ended (found something or failed).
    check_done = Signal()
    # The newest version of the main library (or None) and an error message (or "").
    _latest_found = Signal(object, str)
    # The newest version of every library the add-on is made of.
    _parts_found = Signal(object)
    # Anything its tile shows changed (see tile_state).
    state_changed = Signal()
    # The logo of the site it comes from was downloaded (a file path).
    _source_icon_ready = Signal(str)
    # How many bytes the add-on takes up, counted away from the UI thread.
    _size_found = Signal(object)

    def __init__(self, addon: AddonSource, parent: QWidget) -> None:
        super().__init__(parent)
        self._addon = addon
        self._releases: list[Release] | None = None
        # An add-on whose versions are fixed in this app: its check asks PyPI for the
        # newest version of its main library, which would come with an app update.
        self._pinned = bool(addon.python_packages or addon.variants)
        # An add-on with nothing of its own to download (it only runs on the shared translation engine): installing it only
        # notes that it is there, and once installed its card has no button. Whether it is in use is the Enable / Disable
        # button of its translator section.
        self._runs_on_engine_only = bool(addon.needs_engine and not addon.variants)
        # The state of the shared engine, for an add-on that runs on it (set by the page): its problems and
        # updates are the add-on's too.
        self.engine_state: Callable[[], TileState] | None = None
        self._latest: str | None = None
        self._newest_parts: tuple[str, ...] = ()
        self._checking = False
        # Whether the other versions of the library (newer and older than the one this app ships) were looked up yet.
        self._versions_looked_up = False
        self._looking_up_versions = False
        self._busy_verb = ""
        self._size: int | None = None
        # Whether it is installed but missing files, and whether the last install failed.
        self._problem = False
        self._failed = False
        self._size_found.connect(self._on_size_found)
        # The settings shown under the description (see set_settings_section).
        self._settings_section: QWidget | None = None
        self._cancel = threading.Event()
        self._releases_found.connect(self._on_releases_found)
        self._previous_found.connect(self._on_previous_found)
        self._latest_found.connect(self._on_latest_found)
        self._parts_found.connect(self._on_parts_found)
        self._progress.connect(self._on_progress)
        self._finished.connect(self._on_finished)

        # Stacked top to bottom, for the side panel it is shown in.
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 8, 0)
        layout.setSpacing(8)

        transparent = "background: transparent;"
        top = QHBoxLayout()
        top.setSpacing(10)
        self._status = QLabel(self)
        self._status.setStyleSheet("font-weight: bold; " + transparent)
        top.addWidget(self._status)
        self._badge = QLabel(self)
        top.addWidget(self._badge)
        top.addStretch()
        # Where it comes from, as a small badge with the site's logo; pressing it opens the page.
        page_url = addon_service.page_url(addon)
        source = addon_icons.source_name(page_url)
        badge_style = (
            "QPushButton { border: 1px solid #b9c7d6; border-radius: 10px; padding: 2px 10px; background-color: #f3f6fa; }"
            "QPushButton:hover { background-color: #e3eef9; }"
        )
        # Source on one line and, under it, the library whose version number is shown (when that is another place).
        links = QVBoxLayout()
        links.setSpacing(4)
        source_row = QHBoxLayout()
        source_row.addStretch()
        source_label = QLabel("Source:", self)
        source_label.setStyleSheet("font-weight: bold; background: transparent;")
        source_row.addWidget(source_label)
        self._source_button = QPushButton(source, self)
        self._source_button.setStyleSheet(badge_style)
        self._source_button.setIconSize(QSize(14, 14))
        self._source_button.setAccessibleName(f"Open {addon.name}'s page on {source}")
        self._source_button.setAccessibleDescription(f"Open {addon.name}'s page on {source} in your browser, to read more about it")
        self._source_button.clicked.connect(lambda: QDesktopServices.openUrl(QUrl(page_url)))
        self._source_icon_ready.connect(self._show_source_icon)
        self._load_source_icon(page_url)
        source_row.addWidget(self._source_button)
        links.addLayout(source_row)
        top.addLayout(links)
        layout.addLayout(top)
        # What the add-on is made of, once it is installed: right under the installed version.
        self._parts_view = AddonParts(self)
        layout.addWidget(self._parts_view)
        description = QLabel(addon.description, self)
        description.setWordWrap(True)
        layout.addWidget(description)
        if addon.note:
            note = QLabel(addon.note, self)
            note.setWordWrap(True)
            note.setStyleSheet(SECONDARY_TEXT_STYLE + " " + transparent)
            layout.addWidget(note)
        # The settings go here, right under the description (see set_settings_section); the model or version to
        # install and the buttons come after.
        self._settings_index = layout.count()

        self._version_label = QLabel("Choose model:" if addon.variants else "Choose version:", self)
        self._version_label.setStyleSheet(transparent)
        layout.addWidget(self._version_label)
        self._version_combo = QComboBox(self)
        self._version_combo.setAccessibleName(f"{addon.name} {'Model' if addon.variants else 'Version'}")
        self._version_combo.setMinimumContentsLength(24)
        self._version_combo.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self._version_combo.currentIndexChanged.connect(self._update_buttons)
        # Whether the user picked a version themselves (so a list that is found later doesn't change it).
        self._picked_by_user = False
        self._version_combo.activated.connect(lambda _index: setattr(self, "_picked_by_user", True))
        layout.addWidget(self._version_combo)

        # Shown only while installing: "Downloading:", a bar and its percentage. At 100% "Installing . . ."
        # appears at the right, with dots that come and go, so it is clear something is still happening
        # while the bar sits at 100% for a few seconds.
        progress = QHBoxLayout()
        self._progress_label = QLabel("Downloading:", self)
        self._progress_label.setStyleSheet("font-weight: bold; " + transparent)
        self._progress_label.hide()
        progress.addWidget(self._progress_label)
        self._bar = WaitBar(self, QSize(160, 16), DOWNLOAD_BAR_FILLED)
        self._bar.hide()
        progress.addWidget(self._bar)
        self._percent = QLabel(self)
        self._percent.setStyleSheet(transparent)
        # Room for the whole "100%" from the start, so the end of it is never cut off as the number grows.
        self._percent.setMinimumWidth(self._percent.fontMetrics().horizontalAdvance("100%") + 12)
        self._percent.hide()
        progress.addWidget(self._percent)
        self._installing_label = QLabel("Installing", self)
        self._installing_label.setStyleSheet("font-weight: bold; " + transparent)
        # Wide enough for all the dots, so the text doesn't shift as they come and go.
        self._installing_label.setMinimumWidth(self._installing_label.fontMetrics().horizontalAdvance("Installing . . .") + 6)
        self._installing_label.hide()
        progress.addWidget(self._installing_label)
        progress.addStretch()
        layout.addLayout(progress)
        self._dots = 0
        self._dots_timer = QTimer(self)
        self._dots_timer.setInterval(450)
        self._dots_timer.timeout.connect(self._next_dots)

        # Shown while an older version than the one this app ships is picked.
        self._older_note = QLabel(OLDER_VERSION_TEXT, self)
        self._older_note.setWordWrap(True)
        self._older_note.setStyleSheet(WARNING_TEXT_STYLE + " " + transparent)
        self._older_note.hide()
        layout.addWidget(self._older_note)

        controls = QHBoxLayout()
        self.action_button = QPushButton(self)
        self.action_button.clicked.connect(self._on_action_clicked)
        controls.addWidget(self.action_button)
        controls.addStretch()
        layout.addLayout(controls)
        self._layout = layout
        # Greyed out until a version is picked: a click says so (nothing is said while it is busy).
        DisabledCover(
            self.action_button,
            lambda: "" if self._busy_verb else f"Pick a {'model' if addon.variants else 'version'} first, in the list above the button.",
            "Pick a Model" if addon.variants else "Pick a Version",
        )

        # Only shown while there's something to say.
        self._message = QLabel(self)
        self._message.setStyleSheet(ERROR_TEXT_STYLE + " " + transparent)
        self._message.setWordWrap(True)
        self._message.hide()
        layout.addWidget(self._message)
        # Where the page puts the shared engine's own part, for an add-on that runs on it.
        self.engine_slot = QVBoxLayout()
        layout.addLayout(self.engine_slot)
        layout.addStretch()

        if addon.python_packages or addon.variants or self._runs_on_engine_only:
            # The versions are fixed in this app, so there's nothing to look up (no internet needed).
            self._releases = addon_service.releases(addon)
        if self._runs_on_engine_only:
            self._version_label.hide()
            self._version_combo.hide()
        self._fill_versions()
        self._update_buttons()
        self.refresh_size()

    def refresh_size(self) -> None:
        """Counts how much room the add-on takes (in the background), for its tile."""
        if self._installed_version() is None:
            self._size = None
            return
        threading.Thread(target=lambda: self._size_found.emit(addon_service.installed_size(self._addon.id)), daemon=True).start()

    def _on_size_found(self, size: int) -> None:
        self._size = size if self._installed_version() is not None else None
        self.state_changed.emit()

    def set_settings_section(self, section: QWidget) -> None:
        """Puts a Settings section under the description, above the model or version chooser. It shows while the add-on is installed."""
        self._settings_section = section
        self._layout.insertWidget(self._settings_index, section)
        self._settings_index += 1
        section.setVisible(self._installed_version() is not None)

    def _load_source_icon(self, page_url: str) -> None:
        key = f"site-{addon_icons.host_of(page_url)}"
        path = addon_icons.cached_path(key)
        if path:
            self._show_source_icon(path)
            return

        def work() -> None:
            found = addon_icons.fetch(key, page_url, site_logo=True)
            if found:
                self._source_icon_ready.emit(found)

        threading.Thread(target=work, daemon=True).start()

    def _show_source_icon(self, path: str) -> None:
        picture = QPixmap(path)
        if not picture.isNull():
            self._source_button.setIcon(QIcon(picture))

    def tile_state(self) -> TileState:
        state = self._own_tile_state()
        engine = self.engine_state() if self.engine_state is not None and self._addon.needs_engine else None
        if engine is not None and state.set_up and not self._busy_verb:
            # What it runs on matters too: red when that needs a fix, yellow when it has an update.
            if engine.level in ("error", "missing"):
                return TileState("Needs a fix", "error", True, detail=state.detail)
            if engine.level == "update":
                return TileState("Update Available", "update", True, detail=state.detail)
        return state

    def _own_tile_state(self) -> TileState:
        installed = self._installed_version() is not None
        if self._busy_verb:
            return TileState("Installing...", "busy", installed)
        if self._runs_on_engine_only:
            return TileState("Installed", "on", True) if installed else TileState("Not installed", "off", False)
        detail = _format_size(self._size) if installed and self._size is not None else ""
        if self._problem or self._failed:
            # Red: what to do is said in the panel (reinstall it).
            return TileState("Needs a fix", "error", installed, detail=detail)
        if installed and self.has_update():
            return TileState("Update Available", "update", True, detail=detail)
        if installed:
            return TileState("Up to date", "on", True, detail=detail)
        return TileState("Not installed", "off", False)

    def primary_button(self) -> QWidget:
        """The control that gets the focus when the panel opens."""
        if self.action_button.isEnabled() and not self.action_button.isHidden():
            return self.action_button
        return self._version_combo if self._version_combo.isEnabled() and not self._runs_on_engine_only else self._source_button

    def on_opened(self) -> None:
        pass

    def confirm_leave(self) -> bool:
        return True

    # -- looking up versions ------------------------------------------------------

    def start_check(self) -> bool:
        """Starts looking for newer versions. False if it couldn't start (already
        looking, or busy installing)."""
        if self._checking or self._busy_verb or self._addon.needs_engine:
            return False  # An add-on that runs on the shared engine has nothing of its own to look up.
        self._checking = True
        self._picked_by_user = False
        if self._pinned:
            self._latest = None  # The last answer no longer counts: a new one is on its way.
            self._newest_parts = ()
        self._update_buttons()

        def work() -> None:
            try:
                if self._pinned:
                    latest = addon_service.latest_version(self._addon)
                    if self._addon.python_packages:
                        self._parts_found.emit(addon_service.newest_parts(self._addon))
                    if self._addon.python_packages and not self._addon.variants:
                        try:
                            self._previous_found.emit(addon_service.other_versions(self._addon))
                        except OSError:
                            logging.getLogger(__name__).debug("Couldn't look up older versions", exc_info=True)
                    self._latest_found.emit(latest, "")
                    return
                found = addon_service.releases(self._addon)
            except OSError as error:
                if self._pinned:
                    self._latest_found.emit(None, str(error))
                else:
                    self._releases_found.emit(None, str(error))
                return
            self._releases_found.emit(found, "")

        threading.Thread(target=work, daemon=True).start()
        return True

    def ensure_versions(self) -> None:
        """Looks up the other versions of a library add-on (in the background), when that hasn't been done yet: the list
        otherwise shows only the version this app ships until an update check has run (which may be off, or offline at the start).
        Called when the add-on is opened, so a first install can pick any version, the newest too."""
        if (
            self._versions_looked_up
            or self._looking_up_versions
            or self._checking
            or not self._addon.python_packages
            or self._addon.variants
            or self._addon.needs_engine
        ):
            return
        self._looking_up_versions = True

        def work() -> None:
            try:
                self._previous_found.emit(addon_service.other_versions(self._addon))
            except OSError:
                logging.getLogger(__name__).debug("Couldn't look up the versions", exc_info=True)
                self._looking_up_versions = False  # Tried again the next time it is opened.

        threading.Thread(target=work, daemon=True).start()

    def check_worked(self) -> bool:
        """Whether the last check got an answer."""
        if self._addon.needs_engine:
            return True
        return self._latest is not None if self._pinned else self._releases is not None

    def has_update(self) -> bool:
        """Whether the last check found a newer version than the one there is."""
        if self._addon.needs_engine:
            engine = self.engine_state() if self.engine_state is not None else None
            return bool(self._installed_version() and engine is not None and engine.level == "update")
        if self._pinned:
            return self._installed_version() is not None and (
                self._update_available(self._installed_version()) or self._newer_parts()
            )
        if not self._releases:
            return False
        return self._update_available(self._installed_version())

    def _newer_parts(self) -> bool:
        """Whether any library the installed add-on is made of has a newer version."""
        return addon_service.has_newer_parts(self._addon.id, self._newest_parts)

    def _on_parts_found(self, parts) -> None:
        self._newest_parts = parts

    def _on_previous_found(self, versions) -> None:
        self._versions_looked_up = True
        self._looking_up_versions = False
        newer, older = versions
        selected = self._selected_release()
        self._releases = addon_service.releases(self._addon, list(older), list(newer))
        self._fill_versions()
        for index in range(self._version_combo.count()):
            # Only a version the user picked while the list was being looked up stays picked; otherwise the newest
            # (the top one) is chosen.
            if self._picked_by_user and selected is not None and self._version_combo.itemData(index).version == selected.version:
                self._version_combo.setCurrentIndex(index)
        self._update_buttons()

    def _on_latest_found(self, latest, error: str) -> None:
        self._checking = False
        if latest is not None:
            self._latest = latest
            self._set_message("")
        else:
            self._set_message(error)
        self._update_buttons()
        self.check_done.emit()

    def _on_releases_found(self, found, error: str) -> None:
        self._checking = False
        if found is not None:
            self._releases = found
            self._set_message("" if found else "No downloads were found for this add-on.")
        else:
            self._set_message(error)
        self._fill_versions()
        self._update_buttons()
        self.check_done.emit()

    def _version_note(self, release: Release) -> str:
        """What the list says next to a version of a library: Newer for one that is newer than the one in use."""
        installed = self._installed_version()
        if installed and _version_is_newer(release.version, installed):
            return ", Newer"
        return ""

    def _relabel_versions(self) -> None:
        """The words in the list follow what is installed now, without changing what is picked."""
        if not self._addon.python_packages:
            return
        for index in range(self._version_combo.count()):
            self._version_combo.setItemText(index, self._entry_text(self._version_combo.itemData(index), index))

    def _entry_text(self, release: Release, position: int) -> str:
        """One line of the version list."""
        if self._addon.variants:
            note = f", {release.note}" if release.note else ""
        elif self._addon.python_packages:
            note = self._version_note(release)
        else:
            note = ", Latest Version" if position == 0 else ""
        return f"{release.version}{note}{self._parts_note(release)}  Size: {_format_size(release.size)}"

    def _parts_note(self, release: Release) -> str:
        """", 3 package updates" on the lines that would bring them: the installed one and newer versions."""
        installed = self._installed_version()
        if installed is None or not (release.version == installed or (not self._addon.variants and _version_is_newer(release.version, installed))):
            return ""
        count = addon_service.newer_part_count(self._addon.id, self._newest_parts)
        return f", {count} package update{'s' if count != 1 else ''}" if count else ""

    def _fill_versions(self) -> None:
        self._version_combo.blockSignals(True)
        self._version_combo.clear()
        for position, release in enumerate(self._releases or []):
            self._version_combo.addItem(self._entry_text(release, position), release)
        index = 0
        if self._addon.variants:
            # The one that's installed, when there is one. With several to choose from and none installed,
            # nothing is chosen, so the choice is seen (Install stays grey until one is picked).
            installed = self._installed_version()
            index = next(
                (i for i in range(self._version_combo.count()) if self._version_combo.itemData(i).version == installed),
                -1 if self._version_combo.count() > 1 else 0,
            )
        self._version_combo.setCurrentIndex(index if self._version_combo.count() else -1)
        self._version_combo.blockSignals(False)

    # -- state ----------------------------------------------------------------------

    @property
    def name(self) -> str:
        return self._addon.name

    def _installed_version(self) -> str | None:
        return addon_service.installed_version(self._addon.id)

    def _selected_release(self) -> Release | None:
        return self._version_combo.currentData()

    def _update_available(self, installed: str | None) -> bool:
        if self._addon.variants:
            return False  # The choices are ways to have it, not newer and older.
        if not (installed and self._releases):
            return False
        return _version_is_newer(self._newest_version(), installed)

    def _newest_version(self) -> str:
        """The newest version known (the list is newest first)."""
        return self._releases[0].version

    def _update_buttons(self) -> None:
        self._relabel_versions()
        installed = self._installed_version()
        busy = bool(self._busy_verb)
        selected = self._selected_release()

        other_version = (
            not self._addon.variants
            and selected is not None
            and bool(self._releases)
            and _version_is_newer(self._newest_version(), selected.version)  # Only an older one has the note.
        )
        self._older_note.setVisible(other_version)
        if self._runs_on_engine_only:
            self._status.setText("Not installed" if installed is None else "Installed")
        else:
            self._status.setText("Not installed" if installed is None else f"Installed model: {installed}" if self._addon.variants else f"Installed: Version {installed}")
        self._show_badge(None if self._addon.needs_engine else installed)
        # Installed but missing files: said in the panel, and the tile's edge goes red.
        self._problem = installed is not None and not busy and addon_service.has_problem(self._addon.id)
        if self._problem:
            if not self._message.text():
                self._set_message(PROBLEM_TEXT)
        elif self._message.text() == PROBLEM_TEXT:
            self._set_message("")
        # The voice settings (only a voice engine has any) show while it's installed.
        if self._settings_section is not None:
            self._settings_section.setVisible(installed is not None)

        self._version_combo.setEnabled(bool(self._releases) and not busy)
        if self._checking and not self._releases:
            self._version_combo.setPlaceholderText("Checking...")
        elif not self._releases:
            self._version_combo.setPlaceholderText("Not available")
        else:
            self._version_combo.setPlaceholderText("Select...")

        if busy:
            text = "Cancel"
        elif installed is None:
            text = "Install"
        elif selected is not None and selected.version == installed:
            text = "Update" if self._newer_parts() else "Reinstall"
        elif selected is not None and not self._addon.variants and self._is_newer(selected, installed):
            text = "Update"
        else:
            text = "Install This Version"
        self.action_button.setText(text)
        # Nothing to reinstall or update on one that only runs on the shared engine: once installed, it has no button.
        hide_button = self._runs_on_engine_only and installed is not None and not busy
        if hide_button and self.action_button.hasFocus():
            self._source_button.setFocus()  # Hiding the focused button would hand focus to the sidebar, which switches page.
        self.action_button.setVisible(not hide_button)
        self.action_button.setAccessibleName(f"{text} {self._addon.name}")
        self.action_button.setEnabled(busy or selected is not None)
        # A focused control that is about to be disabled or hidden (Uninstall, once the add-on is gone)
        # would hand focus to the sidebar, which switches the page: it's noted now, and given a
        # control that stays below.
        had_focus = [control for control in (self.action_button, self._version_combo) if control.hasFocus()]
        parts = () if busy else addon_service.installed_parts(self._addon.id)
        if len(parts) < 2 and self._parts_view.focused():
            self._source_button.setFocus()  # Before it is hidden.
        self._parts_view.show_parts(self._addon.name, parts, self._newest_parts)
        for control in had_focus:
            if not (control.isEnabled() and control.isVisibleTo(self)):
                for fallback in (self.action_button, self._source_button):
                    if fallback.isEnabled():
                        fallback.setFocus()
                        break
        self.state_changed.emit()

    def _show_badge(self, installed: str | None) -> None:
        """Green "Up to Date" or yellow "Update Available" next to the
        installed version, once GitHub has been asked."""
        if installed is None:
            self._badge.hide()
            return
        yellow = (
            "background-color: #fff2a8; color: #5c4a00; border: 1px solid #d4b400;"
            " border-radius: 3px; padding: 1px 6px;"
        )
        if self._checking and (self._latest is None if self._pinned else not self._releases):
            text, style = "Checking for updates...", SECONDARY_TEXT_STYLE + " background: transparent;"
        elif self._update_available(installed):
            text = f"Update Available: {self._newest_version()}"
            style = yellow
        elif self._pinned and self._latest is not None:
            text, style = "Latest Release", SUCCESS_TEXT_STYLE + " background: transparent;"
        elif not self._pinned and self._releases:
            text, style = "Latest Release", SUCCESS_TEXT_STYLE + " background: transparent;"
        else:
            self._badge.hide()
            return
        self._badge.setText(text)
        self._badge.setStyleSheet(style)
        self._badge.show()

    def _set_message(self, text: str) -> None:
        self._message.setText(text)
        self._message.setVisible(bool(text))

    def _is_newer(self, release: Release, installed: str) -> bool:
        if not self._addon.variants and _version_is_number(release.version) and _version_is_number(installed):
            return _version_is_newer(release.version, installed)
        versions = [r.version for r in self._releases or []]
        if installed not in versions:
            return True
        return versions.index(release.version) < versions.index(installed)

    # -- installing and removing -------------------------------------------------------

    def _on_action_clicked(self) -> None:
        if self._busy_verb:
            self._cancel.set()
            return
        release = self._selected_release()
        if release is None:
            return
        if self._addon.needs_engine and addon_service.installed_version(self._addon.needs_engine) is None:
            if not self._confirm_engine():
                return
        if self.action_button.text() == "Reinstall" and not self._confirm_reinstall():
            return
        parts = self._parts_to_install(release)
        self._failed = False
        self._busy_verb = "Downloading"
        self._cancel.clear()
        self._set_message("")
        self._show_progress(0.0)
        self._announce(f"Installing {self._addon.name}...")
        self._update_buttons()

        def work() -> None:
            try:
                addon_service.install(
                    self._addon, release, self._progress.emit, self._cancel.is_set, parts
                )
            except addon_service.Cancelled:
                self._finished.emit("Cancelled.")
                return
            except (OSError, ValueError) as error:
                self._finished.emit(f"Couldn't finish installing {self._addon.name}: {error}")
                return
            self._finished.emit("")

        threading.Thread(target=work, daemon=True).start()

    def _parts_to_install(self, release: Release) -> tuple[str, ...]:
        """The library versions to install: the newest for an update, the ones there are for a reinstall or another
        model, and none (the ones the app ships) for a first install or an older version."""
        installed = self._installed_version()
        if installed is None:
            return ()
        if self.action_button.text() == "Update":
            return self._newest_parts
        if self._addon.variants or release.version == installed:
            return addon_service.installed_parts(self._addon.id)
        return ()

    def _confirm_engine(self) -> bool:
        """The engine this add-on runs on is not installed: it comes with it, so the user is told first."""
        engine = addon_service.source(self._addon.needs_engine)
        text = (
            f"{self._addon.name} runs on the {engine.name}, which is not installed yet.\n"
            f"Install both? The {engine.name} is about {_format_size(engine.approx_size)}."
        )
        box = QMessageBox(QMessageBox.Icon.Question, "Add-ons", text, parent=self)
        install = box.addButton("Install Both", QMessageBox.ButtonRole.AcceptRole)
        box.addButton(QMessageBox.StandardButton.Cancel)
        box.setDefaultButton(install)
        box.exec()
        return box.clickedButton() is install

    def _confirm_reinstall(self) -> bool:
        """Short lines, quick to read."""
        text = f"Reinstall {self._addon.name}?\nThe files are downloaded again and replaced."
        box = QMessageBox(QMessageBox.Icon.Question, "Add-ons", text, parent=self)
        reinstall = box.addButton("Reinstall", QMessageBox.ButtonRole.AcceptRole)
        cancel = box.addButton(QMessageBox.StandardButton.Cancel)
        box.setDefaultButton(cancel)
        box.exec()
        return box.clickedButton() is reinstall

    def _on_progress(self, fraction: float) -> None:
        if not self._busy_verb:
            return
        self._show_progress(fraction)

    def _next_dots(self) -> None:
        self._dots = (self._dots + 1) % 4
        self._installing_label.setText("Installing" + " ." * self._dots)

    def _show_progress(self, fraction: float) -> None:
        self._bar.set_fraction(fraction)
        self._percent.setText(f"{round(fraction * 100)}%")
        self._progress_label.show()
        # Downloaded in full: what's left is unpacking and checking, which takes a moment.
        done = round(fraction * 100) >= 100
        self._installing_label.setVisible(done)
        if done and not self._dots_timer.isActive():
            self._dots_timer.start()
        self._bar.show()
        self._percent.show()
        self.state_changed.emit()

    def _on_finished(self, error: str) -> None:
        self._busy_verb = ""
        self._dots_timer.stop()
        self._dots = 0
        self._installing_label.setText("Installing")
        self._installing_label.hide()
        self._progress_label.hide()
        self._bar.hide()
        self._percent.hide()
        if error:
            self._failed = error != "Cancelled."
            self._set_message("" if error == "Cancelled." else f"{error}\nTry installing it again.")
            self._announce(error)
        else:
            self._announce(f"{self._addon.name} is installed.")
            self.refresh_size()
            self.changed.emit()
        self._update_buttons()

    def _announce(self, text: str) -> None:
        QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, text))


@dataclass(frozen=True)
class _OnlineService:
    """What differs between the online services' cards."""

    name: str
    description: str
    note: str
    # Which key it uses (see online_translators), and the setup panel's name (see online_setup_panel).
    engine: str
    setup: str
    # What Disable asks.
    turn_off_text: str
    # For the voices of an online voice engine: its id in online_voices.
    voice_engine: str | None = None
    # Whether it runs on this computer (Ollama), so it needs no internet and has no usage page.
    local: bool = False
    # Whether the service has no free amount: it is paid by use from the first word.
    no_free_amount: bool = False
    # For an engine that reads pictures: its id in online_ocr.
    ocr_engine: str | None = None
    # Whether its key is also used by something else (translating, voices): Disable then only turns this
    # off and leaves the key, where otherwise the key is removed.
    shares_key: bool = False


ONLINE_SERVICES = {
    "translate": _OnlineService(
        name="Google Translate (Online)",
        description="Translates with Google over the internet.",
        note=(
            "The text you scan is sent to Google. It needs a key from Google, which is free for the first "
            "500,000 characters a month and paid after that. The setup steps show how to set a limit. The same key "
            "is used by Google voices and Google Vision, but each one has to be enabled in Google Cloud first."
        ),
        engine=online_translators.GOOGLE,
        setup="translate",
        turn_off_text=(
            "Disable Google Translate? Its key is removed from this computer, and Google voices and Google Vision are "
            "disabled too, since they use the same key. The key stays in your Google account, so you can use it again."
        ),
    ),
    "voices": _OnlineService(
        name="Google voices (Online)",
        description="Very natural voices from Google, over the internet.",
        note=(
            "The text you read with these voices is sent to Google. It uses the same key as Google Translate, but the voices service has to be enabled in Google Cloud first. "
            "Each kind of voice has a free amount a month and is paid after that, and Google has no limit for "
            "voices that could stop the charges. You add its voices in the Voice Manager tab."
        ),
        engine=online_translators.GOOGLE,
        setup="voices",
        voice_engine="google",
        shares_key=True,
        turn_off_text=(
            "Disable Google voices? They stop being offered. The key and the voices you added stay, for when "
            "you turn them on again."
        ),
    ),
    "deepl": _OnlineService(
        name="DeepL (Online)",
        description="Very good translations for about 30 languages, over the internet.",
        note=(
            "The text you scan is sent to DeepL. It needs a key from DeepL. The free plan allows 500,000 "
            "characters a month, and on it DeepL stops translating at the limit instead of charging you "
            "(check this on DeepL's site)."
        ),
        engine=online_translators.DEEPL,
        setup="deepl",
        turn_off_text="Disable DeepL? Its key is removed from this computer. The key stays in your DeepL account, so you can use it again.",
    ),
    "microsoft": _OnlineService(
        name="Microsoft Translator (Online)",
        description="Translates about 100 languages with Microsoft, over the internet.",
        note=(
            "The text you scan is sent to Microsoft. It needs a key and a region from Microsoft Azure. The free "
            "tier allows 2,000,000 characters a month, and on it Microsoft stops translating at the limit "
            "instead of charging you (check this on Microsoft's site)."
        ),
        engine=online_translators.MICROSOFT,
        setup="microsoft",
        turn_off_text="Disable Microsoft Translator? Its key is removed from this computer. The key stays in your Azure account, so you can use it again.",
    ),
    "openai": _OnlineService(
        name="OpenAI (Online)",
        description="Translates with an AI model, which you can tell what the text is.",
        note=(
            "The text you scan is sent to OpenAI. It needs a key from OpenAI. There is no free amount: you pay a "
            "small price for what you use, and OpenAI lets you set a spending limit, which is your real protection."
        ),
        engine=online_translators.OPENAI,
        setup="openai",
        no_free_amount=True,
        turn_off_text=(
            "Disable OpenAI translation? Its key is removed from this computer, and OpenAI voices and OpenAI AI Vision "
            "are disabled too, since they use the same key. Your OpenAI account stays, so you can use it again."
        ),
    ),
    "gemini": _OnlineService(
        name="Gemini (Online)",
        description="Translates with Google's AI, which you can tell what the text is.",
        note=(
            "The text you scan is sent to Google. It needs a key from Google AI Studio. The free tier has limits on "
            "requests, and Google may use what you send on it to improve its products."
        ),
        engine=online_translators.GEMINI,
        setup="gemini",
        no_free_amount=True,
        turn_off_text="Disable Gemini? Its key is removed from this computer, and Gemini AI Vision is disabled too. The key stays in your Google account, so you can use it again.",
    ),
    "claude": _OnlineService(
        name="Claude (Online)",
        description="Translates with Anthropic's AI, which you can tell what the text is.",
        note=(
            "The text you scan is sent to Anthropic. It needs a key from Anthropic. There is no free amount: you pay a "
            "small price for what you use, and you can set a spending limit in its console."
        ),
        engine=online_translators.CLAUDE,
        setup="claude",
        no_free_amount=True,
        turn_off_text="Disable Claude? Its key is removed from this computer, and Claude AI Vision is disabled too. Your Anthropic account stays, so you can use it again.",
    ),
    "ollama": _OnlineService(
        name="Ollama (On this computer)",
        description="Translates with an AI model that runs on this computer, offline and free.",
        note=(
            "Nothing goes over the internet. It needs the Ollama program running, with a model you have pulled, and a "
            "fairly strong computer. You tell it which model to use."
        ),
        engine=online_translators.OLLAMA,
        setup="ollama",
        local=True,
        turn_off_text="Disable Ollama? The model name is forgotten here. Ollama itself and its models stay on this computer.",
    ),
    "openai_voices": _OnlineService(
        name="OpenAI voices (Online)",
        description="Natural voices from OpenAI, over the internet.",
        note=(
            "The text you read with these voices is sent to OpenAI. It uses the same key as OpenAI translation. There is "
            "no free amount: every character is paid for, so set a spending limit on OpenAI's site. You add its voices in "
            "the Voice Manager tab."
        ),
        engine=online_translators.OPENAI,
        setup="openai_voices",
        voice_engine="openai",
        shares_key=True,
        no_free_amount=True,
        turn_off_text="Disable OpenAI voices? They stop being offered. The key and the voices you added stay, for when you turn them on again.",
    ),
    "azure_voices": _OnlineService(
        name="Azure voices (Online)",
        description="Many voices in many languages from Microsoft, over the internet.",
        note=(
            "The text you read with these voices is sent to Microsoft. It needs a Speech key and region from Azure. The "
            "free tier allows 500,000 characters a month, and on it Microsoft stops at the limit instead of charging you "
            "(check this on Microsoft's site). You add its voices in the Voice Manager tab."
        ),
        engine=online_translators.AZURE_SPEECH,
        setup="azure_voices",
        voice_engine="azure",
        turn_off_text="Disable Azure voices? Their key is removed from this computer. The key stays in your Azure account, so you can use it again.",
    ),
    "elevenlabs_voices": _OnlineService(
        name="ElevenLabs voices (Online)",
        description="Very natural voices that read many languages, over the internet.",
        note=(
            "The text you read with these voices is sent to ElevenLabs. It needs a key from ElevenLabs. The free plan "
            "allows about 10,000 characters a month, and on it ElevenLabs stops at the limit instead of charging you "
            "(check this on ElevenLabs' site). You add its voices in the Voice Manager tab."
        ),
        engine=online_translators.ELEVENLABS,
        setup="elevenlabs_voices",
        voice_engine="elevenlabs",
        turn_off_text="Disable ElevenLabs voices? Their key is removed from this computer. The key stays in your ElevenLabs account, so you can use it again.",
    ),
    "google_vision": _OnlineService(
        name="Google Vision (Online)",
        description="Reads the text in pictures very well, over the internet.",
        note=(
            "Each picture you read is sent to Google, which is slower than reading on this computer. It uses the same key as "
            "Google Translate, but the Vision service has to be enabled in Google Cloud first. The first 1,000 pictures a month are free and paid after that, and Google has no limit you "
            "can set that stops the charges."
        ),
        engine=online_translators.GOOGLE,
        setup="google_vision",
        ocr_engine=online_ocr.GOOGLE_VISION,
        shares_key=True,
        turn_off_text="Disable Google Vision? It stops being offered as an OCR engine. The key stays, for Google Translate and the rest.",
    ),
    "azure_vision": _OnlineService(
        name="Azure Vision (Online)",
        description="Reads the text in pictures well, over the internet.",
        note=(
            "Each picture you read is sent to Microsoft, which is slower than reading on this computer. It needs a key and "
            "an address from Azure. The free tier allows about 5,000 pictures a month, and on it Microsoft stops at the limit "
            "instead of charging you (check this on Microsoft's site)."
        ),
        engine=online_translators.AZURE_VISION,
        setup="azure_vision",
        ocr_engine=online_ocr.AZURE_VISION,
        turn_off_text="Disable Azure Vision? Its key is removed from this computer. The key stays in your Azure account, so you can use it again.",
    ),
    "ocr_space": _OnlineService(
        name="OCR.space (Online)",
        description="A free service that reads the text in pictures, over the internet.",
        note=(
            "Each picture you read is sent to OCR.space, which is slower than reading on this computer. The free key allows "
            "25,000 pictures a month and needs no payment card."
        ),
        engine=online_translators.OCR_SPACE,
        setup="ocr_space",
        ocr_engine=online_ocr.OCR_SPACE,
        turn_off_text="Disable OCR.space? Its key is removed from this computer. You can ask for a free key again.",
    ),
    "openai_vision": _OnlineService(
        name="OpenAI AI Vision (Online)",
        description="An AI model that reads the text in pictures, over the internet.",
        note=(
            "Each picture you read is sent to OpenAI, which takes a few seconds, and every picture uses part of your credit "
            "(tokens), so reading often adds up. It uses the same key as OpenAI translation. Set a spending limit on OpenAI's site."
        ),
        engine=online_translators.OPENAI,
        setup="openai_vision",
        ocr_engine=online_ocr.OPENAI_VISION,
        shares_key=True,
        no_free_amount=True,
        turn_off_text="Disable OpenAI AI Vision? It stops being offered as an OCR engine. The key stays, for translating and voices.",
    ),
    "gemini_vision": _OnlineService(
        name="Gemini AI Vision (Online)",
        description="Google's AI model that reads the text in pictures, over the internet.",
        note=(
            "Each picture you read is sent to Google, which takes a few seconds. It uses the same key as Gemini translation. "
            "The free tier limits how much you can send, and Google may use what you send on it to improve its products."
        ),
        engine=online_translators.GEMINI,
        setup="gemini_vision",
        ocr_engine=online_ocr.GEMINI_VISION,
        shares_key=True,
        no_free_amount=True,
        turn_off_text="Disable Gemini AI Vision? It stops being offered as an OCR engine. The key stays, for translating.",
    ),
    "claude_vision": _OnlineService(
        name="Claude AI Vision (Online)",
        description="Anthropic's AI model that reads the text in pictures, over the internet.",
        note=(
            "Each picture you read is sent to Anthropic, which takes a few seconds, and every picture uses part of your credit "
            "(tokens), so reading often adds up. It uses the same key as Claude translation. Set a spending limit in its console."
        ),
        engine=online_translators.CLAUDE,
        setup="claude_vision",
        ocr_engine=online_ocr.CLAUDE_VISION,
        shares_key=True,
        no_free_amount=True,
        turn_off_text="Disable Claude AI Vision? It stops being offered as an OCR engine. The key stays, for translating.",
    ),
    "ollama_vision": _OnlineService(
        name="Ollama AI Vision (On this computer)",
        description="An AI model on this computer that reads the text in pictures, offline and free.",
        note=(
            "Nothing goes over the internet. It needs the Ollama program running, with a model that can see pictures, and a "
            "fairly strong computer. Each picture can take several seconds."
        ),
        engine=online_translators.OLLAMA_VISION,
        setup="ollama_vision",
        ocr_engine=online_ocr.OLLAMA_VISION,
        local=True,
        turn_off_text="Disable Ollama AI Vision? The model name is forgotten here. Ollama itself and its models stay on this computer.",
    ),
}


class OnlineCard(QFrame):
    """An online service (Google Translate, Google voices, DeepL, Microsoft Translator): nothing to
    install, only a key to set up. The card shows how much of the free amount has been used this month."""

    # It was disabled.
    changed = Signal()
    # Anything its tile shows changed (see tile_state).
    state_changed = Signal()

    def __init__(self, parent: QWidget, service: str) -> None:
        super().__init__(parent)
        self.service = service
        self._info = ONLINE_SERVICES[service]
        # What is enabled beside the key: the voices of an online voice engine, or an OCR engine.
        self._feature = (
            online_voices.ENGINES[self._info.voice_engine]
            if self._info.voice_engine
            else online_ocr.Toggle(self._info.ocr_engine)
            if self._info.ocr_engine
            else None
        )
        # Stacked top to bottom, for the side panel it is shown in.
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 8, 0)
        layout.setSpacing(8)
        transparent = "background: transparent;"

        # Top: its state (left) and where it comes from, as a badge with the site's logo (right), like the add-ons.
        top = QHBoxLayout()
        self._status = QLabel(self)
        self._status.setStyleSheet("font-weight: bold; " + transparent)
        top.addWidget(self._status)
        top.addStretch()
        site = addon_icons.SERVICE_SITES.get(service, "")
        if site:
            page_url = f"https://{site}"
            source_label = QLabel("Source:", self)
            source_label.setStyleSheet("font-weight: bold; background: transparent;")
            top.addWidget(source_label)
            source_button = QPushButton(addon_icons.source_name(page_url), self)
            source_button.setStyleSheet(
                "QPushButton { border: 1px solid #b9c7d6; border-radius: 10px; padding: 2px 10px; background-color: #f3f6fa; }"
                "QPushButton:hover { background-color: #e3eef9; }"
            )
            source_button.setIconSize(QSize(14, 14))
            icon_path = addon_icons.cached_path(service, page_url)
            if icon_path:
                source_button.setIcon(QIcon(icon_path))
            source_button.setAccessibleName(f"Open {_short_name(self._info.name)}'s website")
            source_button.clicked.connect(lambda: QDesktopServices.openUrl(QUrl(page_url)))
            top.addWidget(source_button)
        layout.addLayout(top)
        # Shown while there is no internet connection (see needs_internet).
        self.in_use = lambda: False
        self._offline_note = QLabel(self)
        self._offline_note.setWordWrap(True)
        self._offline_note.setStyleSheet(ERROR_TEXT_STYLE + " " + transparent)
        self._offline_note.hide()
        layout.addWidget(self._offline_note)
        description = QLabel(self._info.description, self)
        description.setWordWrap(True)
        layout.addWidget(description)
        note = QLabel(self._info.note, self)
        note.setWordWrap(True)
        note.setStyleSheet(SECONDARY_TEXT_STYLE + " " + transparent)
        layout.addWidget(note)

        # No count is kept: the service's own pages tell the truth about use and costs, and the app can remind about them.
        what = _short_name(self._info.name)
        usage_note = QLabel(
            f"<b><span style='color:{WARNING_COLOR};'>Note:</span> {what} can charge you</b> for what goes over its free amount, "
            f"and may not warn you first. Look at your usage and costs on its own website now and then (the buttons below).",
            self,
        )
        usage_note.setTextFormat(Qt.TextFormat.RichText)
        usage_note.setWordWrap(True)
        # A coloured box, like the one that asks how it went: money is worth noticing.
        usage_note.setStyleSheet(
            "QLabel { background-color: #fff6d6; border: 1px solid #e0b400; border-radius: 6px; padding: 8px; }"
        )
        layout.addWidget(usage_note)
        self._remind_box = QCheckBox("Remind Me to Check My Usage Each Time the App Starts", self)
        self._remind_box.setStyleSheet(transparent)
        self._remind_box.setAccessibleDescription(
            f"Each time the app starts, a reminder tells you to look at your usage on {what}'s own website"
        )
        self._remind_box.toggled.connect(self._on_remind_toggled)
        layout.addWidget(self._remind_box)
        self._usage_widgets = [usage_note, self._remind_box]
        if service in NOT_TESTED:
            # Nobody has tried this one with a real account yet: whoever has can say how it went (it opens Feedback or Problem).
            # A coloured box, so it is noticed: the words, and the two buttons under them.
            tried_box = QFrame(self)
            tried_box.setObjectName("triedBox")
            tried_box.setStyleSheet(
                "QFrame#triedBox { background-color: #fff6d6; border: 1px solid #e0b400; border-radius: 6px; }"
                " QLabel { border: none; background: transparent; }"
            )
            tried = QVBoxLayout(tried_box)
            question = QLabel(
                f"<b><span style='color:{WARNING_COLOR};'>Note:</span></b> <b>Have you tried it?</b> I'm a solo developer, so I haven't had the resources to test every add-on. "
                "Please tell me whether it works, so more people can be told. Thanks!",
                tried_box,
            )
            question.setTextFormat(Qt.TextFormat.RichText)
            question.setWordWrap(True)
            tried.addWidget(question)
            buttons = QHBoxLayout()
            self._tried_buttons = []
            for words, text in (("Works", "works"), ("Doesn't Work", "does not work")):
                button = QPushButton(words, tried_box)
                button.setAutoDefault(False)
                button.setAccessibleName(f"{words}: report that {_short_name(self._info.name)} {text}")
                button.clicked.connect(lambda _checked=False, text=text: self._report_how_it_went(text))
                buttons.addWidget(button)
                self._tried_buttons.append(button)
            buttons.addStretch()
            tried.addLayout(buttons)
            layout.addWidget(tried_box)
            self._tried_service, self._tried_question = service, question
            self._show_tried()

        # The steps to set it up, and the place for the key, under the info.
        self.setup = OnlineSetup(self, self._info.setup)
        self.setup.key_changed.connect(self.changed)
        # Under the usage: the service's own pages for what has really been used and what it costs.
        links = QHBoxLayout()
        link_buttons = self.setup.usage_link_buttons(self)
        for button in link_buttons:
            links.addWidget(button)
        links.addStretch()
        layout.insertLayout(layout.indexOf(usage_note) + 1, links)
        self._usage_widgets.extend(link_buttons)
        layout.addWidget(self.setup)
        layout.addStretch()
        # Bottom right: Disable.
        controls = QHBoxLayout()
        controls.addStretch()
        self._turn_off_button = QPushButton("Disable", self)
        self._turn_off_button.setStyleSheet(DANGER_BUTTON_STYLE)
        self._turn_off_button.setAccessibleDescription("Stop using this service on this computer")
        self._turn_off_button.clicked.connect(self._on_turn_off)
        controls.addWidget(self._turn_off_button)
        layout.addLayout(controls)
        self.refresh()

    def _report_how_it_went(self, text: str) -> None:
        """Works / Doesn't Work: Feedback or Problem opens with the service named, to say how it went."""
        from ui.help.report_dialog import ReportDialog

        window = self.window()
        report = getattr(window, "_system_report", None)
        name = _short_name(self._info.name)
        start = f"{name} {text} for me." if text == "works" else f"{name} does not work for me. What happened: "
        if ReportDialog(report, window, message=start).exec() == QDialog.DialogCode.Accepted:
            tried_reports.mark_answered(self._tried_service)  # Sent: the card stops asking.
            self._show_tried()

    def _show_tried(self) -> None:
        """Once a report was sent, the question turns into a thank you and the two buttons go (focus first leaves the one pressed)."""
        if not tried_reports.answered(self._tried_service):
            return
        if any(button.hasFocus() for button in self._tried_buttons):
            self.setup.focus_key()  # Not on the sidebar: that would switch the page.
        self._tried_question.setText("<b>Thank you!</b> You told me how it went. You can still use Feedback or Problem if that changes.")
        for button in self._tried_buttons:
            button.hide()

    def set_settings_section(self, section: QWidget) -> None:
        """Puts a Settings section above the setup (it shows itself while the service is ready)."""
        layout = self.layout()
        layout.insertWidget(layout.indexOf(self.setup), section)

    def needs_internet(self) -> bool:
        """Whether this service stops working without a connection (Ollama runs on this computer)."""
        return not self._info.local

    def offline(self) -> bool:
        return self._is_on() and self.needs_internet() and not connectivity.is_connected()

    def tile_state(self) -> TileState:
        on = self._is_on()
        if not on:
            return TileState("Not set up", "off", False)
        if self.offline():
            return TileState("No\nInternet", "error", True)
        return TileState("Ready", "on", True)

    def primary_button(self) -> QWidget:
        """The control that gets the focus when the panel opens."""
        return self.setup._key_edit

    def on_opened(self) -> None:
        self.setup.show_saved()

    def confirm_leave(self) -> bool:
        return self.setup.confirm_leave()

    def _is_on(self) -> bool:
        if self._feature is not None:
            return self._feature.is_installed()
        return online_translators.key(self._info.engine) is not None

    def refresh(self) -> None:
        on = self._is_on()
        offline = self.offline()
        self._status.setText("No internet" if offline else "Ready" if on else "Not set up")
        self._status.setStyleSheet(
            (f"color: {ERROR_COLOR}; " if offline else f"color: {SUCCESS_COLOR}; " if on else "color: #555555; ")
            + "font-weight: bold; background: transparent;"
        )
        self._offline_note.setVisible(offline)
        if offline:
            self._offline_note.setText(
                "There is no internet connection, so this can't work now."
                + (" It is in use: enable another one in the Add-ons tab to keep going." if self.in_use() else "")
            )
        self._turn_off_button.setVisible(on)
        self.setup.set_compact(on)
        # Ollama runs on this computer: nothing to look up.
        for widget in self._usage_widgets:
            widget.setVisible(on and not self._info.local)
        self._remind_box.blockSignals(True)
        self._remind_box.setChecked(usage_reminders.reminds(self.service))
        self._remind_box.blockSignals(False)
        self.state_changed.emit()

    def _on_remind_toggled(self, checked: bool) -> None:
        usage_reminders.set_reminds(self.service, checked)
        self.refresh()

    def _on_turn_off(self) -> None:
        if QMessageBox.question(self, self._info.name, self._info.turn_off_text) != QMessageBox.StandardButton.Yes:
            return
        try:
            if self._feature is not None and self._info.shares_key:
                self._feature.disable()  # Its key is used by other things too, so only this one is disabled.
            else:
                online_translators.remove_key(self._info.engine)
                if self._feature is not None:
                    self._feature.disable()
        except OSError as error:
            QMessageBox.critical(self, self._info.name, f"Couldn't disable it: {error}")
            return
        # Disable is about to be hidden: the focus moves to a control that stays, so it doesn't
        # fall back to the sidebar (which would switch the page).
        self.setup.focus_key()
        self.setup.show_saved()
        self.refresh()
        self.changed.emit()


# Shown in an add-on's panel when it is installed but some of its files are gone.
OLDER_VERSION_TEXT = (
    "This older version wasn't tested with this app and may not work. "
    "The other libraries it needs stay as this app ships them."
)
PROBLEM_TEXT = "Some of its files are missing or damaged. Press Reinstall to fix this."

# One short line on what each add-on or service is, shown on its tile (the panel has the full text).
BLURBS = {
    "tesseract": "Classic OCR, installed separately",
    "windows_ocr": "Comes with Windows",
    "rapidocr": "Reads the text in pictures",
    "kokoro": "Natural-sounding AI voices",
    "piper": "Fast, natural voices",
    "argos": "Offline translation, many languages",
    "opusmt": "Accurate, small download per language",
    "nllb": "One model, about 200 languages",
    "m2m100": "One model, about 100 languages",
    "translate": "Translates with Google",
    "voices": "Natural voices from Google",
    "deepl": "Very good translations",
    "microsoft": "Translates about 100 languages",
    "openai": "AI translation you can guide",
    "gemini": "Google's AI translation",
    "claude": "Anthropic's AI translation",
    "ollama": "AI translation on this computer",
    "openai_voices": "Natural voices from OpenAI",
    "azure_voices": "Many voices from Microsoft",
    "elevenlabs_voices": "Very natural voices",
    "google_vision": "Reads the text in pictures",
    "azure_vision": "Reads the text in pictures",
    "ocr_space": "Reads the text in pictures",
    "openai_vision": "An AI that reads pictures",
    "gemini_vision": "Google's AI reads pictures",
    "claude_vision": "Anthropic's AI reads pictures",
    "ollama_vision": "An AI that reads pictures",
}


def _short_name(name: str) -> str:
    """The name on a tile: where it runs is said by the tag instead."""
    for suffix in (" (Online)", " (On this computer)"):
        name = name.removesuffix(suffix)
    return name


def _where(info: _OnlineService) -> str:
    """Local when it runs on this computer, Online when the text or picture goes over the internet."""
    return "Local" if info.engine in (online_translators.OLLAMA, online_translators.OLLAMA_VISION) else "Online"


def _cost(info: _OnlineService) -> str:
    """Free when it costs nothing, Free* when it is free up to a limit, Paid when every use is paid for."""
    if info.engine in (online_translators.OLLAMA, online_translators.OLLAMA_VISION) or info.ocr_engine == online_ocr.OCR_SPACE:
        return "Free"
    if info.no_free_amount and info.engine != online_translators.GEMINI:
        return "Paid"
    return "Free*"


def _online_tag(info: _OnlineService) -> str:
    """A few words on what an online service costs and where it runs."""
    if info.engine in (online_translators.OLLAMA, online_translators.OLLAMA_VISION):
        return "No internet needed. Free"
    if info.ocr_engine == online_ocr.OCR_SPACE:
        return "Needs internet. Free"
    if info.engine == online_translators.GEMINI:
        return "Needs internet. Free up to a limit"
    if info.no_free_amount:
        return "Needs internet. Pay as you use"
    return "Needs internet. Free up to a limit"


# The services that are built but never tried with a real key or account (only their error messages and a
# stand-in). Their tile gets an orange edge and a "Not tested" tag. Take one out when it has been tried.
NOT_TESTED = frozenset({
    "deepl", "microsoft", "openai", "gemini", "claude", "ollama",
    "openai_voices", "azure_voices", "elevenlabs_voices",
    "google_vision", "azure_vision", "ocr_space", "openai_vision", "gemini_vision", "claude_vision", "ollama_vision",
})

# The outline of a tile: green while the add-on is in use, yellow while it is used by some read areas but is not
# the default, red when something is wrong. The words in the tile say the same, for screen readers.
USE_COLOR = SUCCESS_COLOR
ALSO_COLOR = "#e0b400"
ERROR_OUTLINE = "#c62828"
STATUS_COLORS = {"on": SUCCESS_COLOR, "update": "#7a5c00", "busy": "#1a5fb4", "off": "#555555", "error": ERROR_COLOR, "missing": ERROR_COLOR}
TILE_HEIGHT = 92
TILE_MIN_WIDTH = 190
TILE_MAX_WIDTH = 300
TILE_GAP = 10
TILE_COLUMNS = 5
# How often the internet connection is looked at.
CONNECTION_CHECK_MS = 20_000
ICON_SIZE = 32
# The picture in the title of the side panel: this tall, and as wide as its own shape needs up to the maximum.
TITLE_ICON_HEIGHT = 36
TITLE_ICON_MAX_WIDTH = 150
GRAY_ICON_STYLE = "background-color: #c9ced4; border-radius: 6px; color: #4a4f55; font-size: 8px; font-weight: bold;"
TAB_STYLE = (
    "QTabBar::tab { font-size: 15px; font-weight: bold; padding: 8px 24px; color: #8a8f96;"
    " background-color: #eceff3; border: 1px solid #c9d1da; border-bottom: 1px solid #000000; }"
    "QTabBar::tab:selected { color: #000000; background-color: #ffffff; border: 1px solid #000000;"
    " border-bottom: 4px solid #000000; }"
    "QTabBar::tab:hover:!selected { color: #333333; background-color: #dde3ea; }"
)


def _group_heading(text: str, parent: QWidget) -> QWidget:
    """A bigger title than the page's other sections have, with a colored line to its right: the groups
    (OCR Engines, Voice Engines, Translators) are the main parts of this page."""
    heading = QWidget(parent)
    row = QHBoxLayout(heading)
    row.setContentsMargins(0, 12, 0, 0)
    row.setSpacing(10)
    label = QLabel(text, heading)
    label.setStyleSheet("font-size: 18px; font-weight: bold; color: #000000;")
    row.addWidget(label)
    line = QFrame(heading)
    line.setFrameShape(QFrame.Shape.HLine)
    line.setStyleSheet("color: #000000;")
    row.addWidget(line, 1)
    return heading


# The Manage words along the bottom of a tile: plain, and bold while the pointer is over the tile or it has the keyboard focus.
HINT_STYLE = "font-weight: normal; background: transparent;"
HINT_STYLE_BOLD = "font-weight: bold; background: transparent;"


class AddonTile(QPushButton):
    """One add-on or online service as a tile: icon, name, what state it is in, a few words on what it
    is and what pressing does. The tile is a single button, so pressing it anywhere opens its panel, and
    a screen reader reads it as one control."""

    # The picture came from the internet (a file path).
    _icon_ready = Signal(str)

    def __init__(self, parent: QWidget, card: "AddonCard | OnlineCard", key: str, name: str, tag: str, site: str, where: str, cost: str, blurb: str) -> None:
        super().__init__(parent)
        self.card = card
        self._where = where
        self._cost = cost
        self._name = name
        self._tag = tag
        self._not_tested = key in NOT_TESTED
        self._mark = None
        self.set_up = False
        # The home page's picture, once there is one (the panel shows it too).
        self.picture: QPixmap | None = None
        self.setObjectName("addonTile")
        self.setFixedHeight(TILE_HEIGHT)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 8, 10, 5)
        layout.setSpacing(2)

        top = QHBoxLayout()
        top.setSpacing(8)
        self._icon = QLabel(self)
        self._icon.setFixedSize(ICON_SIZE, ICON_SIZE)
        self._icon.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # The gray square says so until the home page's picture is there, and for ones without a logo.
        self._icon.setText("No\nicon")
        self._icon.setStyleSheet(GRAY_ICON_STYLE)
        self._icon_ready.connect(self._show_icon)
        self._load_icon(key, site)
        top.addWidget(self._icon, 0, Qt.AlignmentFlag.AlignTop)
        name_label = ElidedLabel(self)
        name_label.set_full_text(name)
        name_label.setStyleSheet("font-weight: bold; background: transparent;")
        # Under the name: where it works, on this computer or over the internet.
        where_label = QLabel(where, self)
        colors = {
            "Local": "background-color: #e3f3e6; color: #1e6b34;",
            "Built in": "background-color: #ece9f7; color: #4a3b8f;",
        }.get(where, "background-color: #e3eef9; color: #1a4f8b;")
        where_label.setStyleSheet(f"{colors} {PILL_STYLE}")
        # Next to it: what it costs. Free is green; Free* (free up to a limit) and Paid are light red.
        cost_label = QLabel(cost, self)
        cost_label.setVisible(bool(cost))  # Nothing for what is built in: it is part of Windows.
        if cost == "Free":
            cost_colors = "background-color: #e3f3e6; color: #1e6b34;"
        elif cost == "Free*":
            cost_colors = "background-color: #fff3c4; color: #7a5c00;"  # Free up to a limit.
        else:
            cost_colors = f"background-color: #fde8e8; color: {ERROR_COLOR};"
        cost_label.setStyleSheet(f"{cost_colors} {PILL_STYLE}")
        badges = QHBoxLayout()
        badges.setSpacing(4)
        badges.setContentsMargins(0, 2, 0, 0)
        badges.addWidget(where_label)
        badges.addWidget(cost_label)
        badges.addStretch()
        texts = QVBoxLayout()
        texts.setSpacing(1)
        texts.addWidget(name_label)
        texts.addLayout(badges)
        top.addLayout(texts, 1)
        # What state it is in sits in the top right corner, on one line (cut with "..." if there is no room).
        self._status = ElidedLabel(self)
        self._status.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignTop)
        # Under it, when there is an update: "Update Available" in bold yellow (plain text, not a tag).
        status_column = QVBoxLayout()
        status_column.setSpacing(2)
        status_column.addWidget(self._status, 0, Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignRight)
        self._update_tag = QLabel("Update Available", self)
        self._update_tag.setStyleSheet(f"font-weight: bold; color: {UPDATE_COLOR}; background: transparent;")
        self._update_tag.hide()
        status_column.addWidget(self._update_tag, 0, Qt.AlignmentFlag.AlignRight)
        status_column.addStretch()
        top.addLayout(status_column)
        self._status_dot = QLabel("●", self)  # An update is available.
        self._status_dot.setStyleSheet("color: #e0b400; font-size: 24px; background: transparent;")
        self._status_dot.hide()
        top.addWidget(self._status_dot, 0, Qt.AlignmentFlag.AlignTop)
        layout.addLayout(top)

        # One short line on what it is, cut with "..." if the tile is too narrow.
        self._blurb_text = blurb
        self._blurb_lines = 1
        self._blurb = QLabel(blurb, self)
        self._blurb.setStyleSheet("color: #555555; font-size: 11px; background: transparent;")
        self._blurb.setMinimumWidth(10)
        self._blurb.setContentsMargins(0, 2, 0, 0)
        layout.addWidget(self._blurb)

        layout.addStretch()
        bottom = QHBoxLayout()
        # Bottom left, for what runs on the shared engine: its picture and whether it is installed.
        self._engine_note = QLabel(self)
        self._engine_note.setTextFormat(Qt.TextFormat.RichText)
        self._engine_note.setStyleSheet("font-size: 11px; font-weight: bold; background: transparent;")
        self._engine_note.hide()
        bottom.addWidget(self._engine_note, 0, Qt.AlignmentFlag.AlignVCenter)
        self._detail = QLabel(self)
        self._detail.setStyleSheet("color: #555555; font-size: 11px; background: transparent;")
        bottom.addWidget(self._detail)
        bottom.addStretch()
        # For an OCR engine or a translator: whether it is the one in use (default_check), and the names of the read
        # areas that use it though it is not (areas_using). Shown top right and as the tile's outline.
        self.default_check = None
        self.areas_using = None
        # For an add-on that runs on the shared translation engine: whether the engine is installed (said beside Manage).
        self.engine_check = None
        # Its small picture (a file path, or None), shown before "Engine Installed".
        self.engine_icon = None
        # For a tile that is left out of the lists while this is true (the engine, once a translator uses it).
        self.hide_when = None
        # Whether it can be enabled or disabled (the translation engine can't: it is only what translators run on).
        self.switchable = True
        bottom.addStretch()
        self._hint = QLabel(self)
        self._hint.setStyleSheet(HINT_STYLE)
        bottom.addWidget(self._hint)
        # Bottom right, only on a service that was never tried with a real key or account.
        self._untested_label = QLabel("Not tested", self)
        self._untested_label.setStyleSheet("background-color: #fff0d9; color: #8a4b00; " + PILL_STYLE)
        self._untested_label.setVisible(self._not_tested)
        bottom.addWidget(self._untested_label)
        layout.addLayout(bottom)

        # The labels let the click through to the tile.
        for child in self.findChildren(QLabel):
            child.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
        self.update_state()

    def enterEvent(self, event) -> None:
        super().enterEvent(event)
        self._bold_hint(True)

    def leaveEvent(self, event) -> None:
        super().leaveEvent(event)
        self._bold_hint(self.hasFocus())

    def focusInEvent(self, event) -> None:
        super().focusInEvent(event)
        self._bold_hint(True)

    def focusOutEvent(self, event) -> None:
        super().focusOutEvent(event)
        self._bold_hint(self.underMouse())

    def _bold_hint(self, bold: bool) -> None:
        """Manage is plain, and bold while the pointer is over the tile or the tile has the keyboard focus."""
        style = HINT_STYLE_BOLD if bold else HINT_STYLE
        if self._hint.styleSheet() != style:
            self._hint.setStyleSheet(style)

    def hide_bottom_row(self) -> None:
        """Only the size along the bottom, no Manage or notes (the engine's tile)."""
        for label in (self._hint, self._engine_note, self._untested_label):
            label.hide()
            label.setMaximumHeight(0)

    def is_left_out(self) -> bool:
        return self.hide_when is not None and self.hide_when()

    def set_blurb(self, text: str, lines: int = 1) -> None:
        """Changes the words about what it is: one line cut with "..." when the tile is narrow, or (lines) more
        than one, wrapped."""
        self._blurb_text = text
        self._blurb_lines = lines
        self._blurb.setWordWrap(lines > 1)
        self._blurb.setMaximumHeight(self._blurb.fontMetrics().lineSpacing() * lines + 4 if lines > 1 else 16777215)
        self._elide_blurb()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._elide_blurb()

    def _elide_blurb(self) -> None:
        if self._blurb_lines > 1:
            self._blurb.setText(self._blurb_text)
            return
        room = max(self.width() - 12 - 8 - 6, 10)  # Less the tile's margins and its left edge.
        self._blurb.setText(self._blurb.fontMetrics().elidedText(self._blurb_text, Qt.TextElideMode.ElideRight, room))

    def _load_icon(self, key: str, site: str) -> None:
        path = addon_icons.cached_path(key, site)
        if path:
            self._show_icon(path)
        elif site:
            def work() -> None:
                found = addon_icons.fetch(key, site)
                if found:
                    self._icon_ready.emit(found)

            threading.Thread(target=work, daemon=True).start()

    def _show_icon(self, path: str) -> None:
        picture = QPixmap(path)
        if not picture.isNull():
            self.picture = picture
            self._icon.setText("")
            self._icon.setStyleSheet("background: transparent;")
            self._icon.setPixmap(
                picture.scaled(ICON_SIZE, ICON_SIZE, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
            )

    def update_state(self) -> None:
        state = self.card.tile_state()
        self.set_up = state.set_up
        is_default = bool(self.default_check and self.default_check())
        used_in = [] if is_default or self.areas_using is None else self.areas_using()
        self._detail.setText(state.detail)
        self._hint.setTextFormat(Qt.TextFormat.RichText)
        hint = []
        engine_text = ""
        if self.engine_check is not None:
            engine_ok = self.engine_check()
            icon = self.engine_icon() if self.engine_icon is not None else None
            picture = f'<img src="{html.escape(icon.replace(chr(92), "/"))}" width="14" height="14"> ' if icon else ""
            engine_text = (
                f'{picture}<span style="color:{SUCCESS_COLOR if engine_ok else ERROR_COLOR}">'
                f'{"Engine Installed" if engine_ok else "Engine Required"}</span>'
            )
        self._engine_note.setText(engine_text)
        self._engine_note.setVisible(bool(engine_text))
        if state.set_up:
            hint.append("Manage")
        self._hint.setText("&nbsp;&nbsp;".join(hint))
        if state.level in ("error", "missing"):
            mark = "error"  # Something is wrong or missing: the red outline.
        elif self.default_check is not None:
            mark = "use" if is_default else "also" if used_in else ""
        else:
            mark = "use" if state.level in ("on", "update") else ""
        # At the right end of the row of tags, in words: Enabled (green) or Used in (yellow), a yellow circle when there is
        # an update, and the words for what is happening or wrong. Nothing when it is simply not set up. One line: when
        # there is not room for all of it, it is cut with "..." and the tooltip has all of it.
        words, color = "", "#000000"
        if state.level in ("busy", "error", "missing"):
            words, color = state.status.replace(chr(10), " "), STATUS_COLORS[state.level]
        elif mark == "use":
            words, color = "Enabled", USE_COLOR
        elif mark == "also":
            names = used_in[0] if len(used_in) == 1 else f"{len(used_in)} areas"
            words, color = f"Used in {names}", "#7a5c00"
        elif state.set_up and self.default_check is not None and self.switchable:
            # Set up, but not the one in use (an OCR engine or translator): said in the same place as Enabled.
            words, color = "Disabled", ERROR_COLOR
        self._status.set_full_text(words)
        self._status.setStyleSheet(f"font-weight: bold; color: {color}; background: transparent;")
        self._status.setVisible(bool(words))
        self._update_tag.setVisible(state.level == "update")
        self._status_dot.setVisible(False)  # Hidden for now: the tile's outline says it (the dot may come back).
        self._status_dot.setToolTip(state.status if state.level == "update" else "")
        # The outline shows a problem or an update first (red, yellow), whether or not it is enabled; else Enabled's green.
        outline_mark = "update" if mark != "error" and state.level == "update" else mark
        if outline_mark != self._mark:
            self._mark = outline_mark
            outline = {"use": USE_COLOR, "also": ALSO_COLOR, "error": ERROR_OUTLINE, "update": "#e0b400"}.get(outline_mark)
            border = f"2px solid {outline}" if outline else "1px solid #b9c7d6"
            self.setStyleSheet(
                f"#addonTile {{ background-color: #ffffff; border: {border}; border-radius: 6px; }}"
                f"#addonTile:hover {{ background-color: #eef4fb; }}"
                f"#addonTile:focus {{ border: 2px solid #1a5fb4; border-radius: 6px; }}"
            )
        status = state.status.lower() if state.level != "off" else "not set up"
        self.setAccessibleName(f"{self._name}, {status}{', enabled' if mark == 'use' else ', disabled' if state.set_up and self.default_check is not None and self.switchable and mark != 'also' else ''}")
        details = [part for part in (self._blurb_text, self._where, self._cost, self._tag) if part]
        if state.bar_text:
            details.append(state.bar_text)
        if state.detail:
            details.append(f"Size {state.detail}")
        if self._not_tested:
            details.append("Not tested yet with a real key or account")
        if is_default:
            details.append("Enabled")
        elif used_in:
            details.append(f"Used in {', '.join(used_in)}")
        details.append("Press to open its options" if state.set_up else "Press to set it up")
        self.setAccessibleDescription(". ".join(details))


class AddonDetailPanel(SlidePanel):
    """Slides in from the right for one tile: the add-on or service shown whole, with its models,
    Install, settings and Uninstall. One panel holds all the cards and shows the one that was pressed."""

    def __init__(self, parent: QWidget) -> None:
        super().__init__(parent, "addonDetailPanel")
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(10)
        header = QHBoxLayout()
        header.setSpacing(8)
        self._title_icon = QLabel(self)
        self._title_icon.setFixedSize(TITLE_ICON_HEIGHT, TITLE_ICON_HEIGHT)
        header.addWidget(self._title_icon)
        self._title = QLabel(self)
        self._title.setStyleSheet("font-size: 14px; font-weight: bold;")
        header.addWidget(self._title, 1)
        self._close_button = QPushButton("Close", self)
        self._close_button.clicked.connect(self.slide_out)
        header.addWidget(self._close_button)
        layout.addLayout(header)
        scroll = QScrollArea(self)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        self._scroll = scroll
        # Only the card shown is in the box that scrolls, so a tall card doesn't leave blank room under a short one.
        self._stack = QWidget(scroll)
        self._stack_layout = QVBoxLayout(self._stack)
        self._stack_layout.setContentsMargins(0, 0, 0, 0)
        scroll.setWidget(self._stack)
        layout.addWidget(scroll, 1)
        self.focus_widget = self._close_button
        self.card: "AddonCard | OnlineCard | None" = None
        self._titles: dict[QWidget, str] = {}

    def add_card(self, card: "AddonCard | OnlineCard", title: str) -> None:
        self._stack_layout.addWidget(card)
        card.hide()
        self._titles[card] = title

    def panel_width(self, page_width: int) -> int:
        return min(page_width, max(640, page_width // 2))

    def can_close(self) -> bool:
        """What is typed in a card's setup and not saved is asked about before the panel closes."""
        return self.card is None or self.card.confirm_leave()

    def set_title_picture(self, picture: QPixmap | None) -> None:
        """The same picture as on the tile, or the gray square. Called again when the picture arrives late."""
        if picture is not None:
            self._title_icon.setText("")
            self._title_icon.setStyleSheet("background: transparent;")
            # Its own shape: a wide logo gets room to be wide, up to a limit.
            shown = picture.scaled(
                TITLE_ICON_MAX_WIDTH, TITLE_ICON_HEIGHT, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation
            )
            self._title_icon.setFixedSize(shown.width(), TITLE_ICON_HEIGHT)
            self._title_icon.setPixmap(shown)
        else:
            self._title_icon.setPixmap(QPixmap())
            self._title_icon.setFixedSize(TITLE_ICON_HEIGHT, TITLE_ICON_HEIGHT)
            self._title_icon.setText("No\nicon")
            self._title_icon.setAlignment(Qt.AlignmentFlag.AlignCenter)
            self._title_icon.setStyleSheet(GRAY_ICON_STYLE.replace("8px", "7px"))

    def glide_to_update(self, target_widget: QWidget | None) -> None:
        """Scrolls (a short glide, not a jump) to the "Update Available" line, when it is shown and out of sight."""
        if target_widget is None or not target_widget.isVisible():
            return
        self._stack.layout().activate()  # So the scroll range and the line's place are the real ones.
        bar = self._scroll.verticalScrollBar()
        target = min(bar.maximum(), max(0, target_widget.mapTo(self._stack, QPoint(0, 0)).y() - 12))
        if target == bar.value():
            return
        self._glide = QPropertyAnimation(bar, b"value", self)
        self._glide.setDuration(SCROLL_GLIDE_MS)
        self._glide.setStartValue(bar.value())
        self._glide.setEndValue(target)
        self._glide.setEasingCurve(QEasingCurve.Type.InOutCubic)
        self._glide.start()

    def slide_in(
        self, card: "AddonCard | OnlineCard | None" = None, picture: QPixmap | None = None, to_update: "QWidget | None" = None
    ) -> None:
        if card is None:
            card = self.card or next(iter(self._titles))
        self.card = card
        title = self._titles[card]
        self._title.setText(title)
        self.set_title_picture(picture)
        self._close_button.setAccessibleDescription(f"Close {title}")
        for page in self._titles:
            page.setVisible(page is card)
        card.on_opened()
        self.focus_widget = card.primary_button()
        super().slide_in()
        # Every add-on opens at its top, not where the last one was scrolled to (the focus can move it, so after).
        self._scroll.verticalScrollBar().setValue(0)
        QTimer.singleShot(0, lambda: self._scroll.verticalScrollBar().setValue(0))
        if to_update is not None:
            QTimer.singleShot(SCROLL_DELAY_MS, lambda: self.glide_to_update(to_update))


class BuiltInCard(QWidget):
    """Something that comes with the app or Windows: nothing to install, only its settings."""

    state_changed = Signal()

    def __init__(self, parent: QWidget, description: str, note: str, section: OcrEngineSettings) -> None:
        super().__init__(parent)
        self._section = section
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 8, 0)
        layout.setSpacing(8)
        status = QLabel("Built in. Always ready.", self)
        status.setStyleSheet("font-weight: bold;")
        layout.addWidget(status)
        for text, style in ((description, ""), (note, SECONDARY_TEXT_STYLE)):
            label = QLabel(text, self)
            label.setWordWrap(True)
            label.setStyleSheet(style)
            layout.addWidget(label)
        layout.addWidget(section)
        layout.addStretch()

    def tile_state(self) -> TileState:
        return TileState("Ready", "on", True, detail="Built-in")

    def primary_button(self) -> QWidget:
        return self._section.toggle_button()

    def on_opened(self) -> None:
        self._section.refresh()

    def confirm_leave(self) -> bool:
        return True


class TesseractCard(QWidget):
    """Tesseract is a program installed on the computer by itself, so there is nothing to download here: this
    app finds it (in the usual places), or the user points to its tesseract.exe."""

    state_changed = Signal()
    # Where Tesseract is (or whether it is there) changed.
    changed = Signal()

    def __init__(self, parent: QWidget, prefs: OcrPreferences, section: OcrEngineSettings) -> None:
        super().__init__(parent)
        self._prefs = prefs
        self._section = section
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 8, 0)
        layout.setSpacing(8)
        self._status = QLabel(self)
        self._status.setStyleSheet("font-weight: bold;")
        layout.addWidget(self._status)
        intro = QLabel(
            "Tesseract is a free OCR program that is installed on this computer by itself. This app looks for it in "
            "the usual places (Program Files) and wherever Windows finds programs. If you have it somewhere else, "
            "locate its tesseract.exe.",
            self,
        )
        intro.setWordWrap(True)
        layout.addWidget(intro)
        self._path_label = QLabel(self)
        self._path_label.setWordWrap(True)
        self._path_label.setStyleSheet(SECONDARY_TEXT_STYLE)
        self._path_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        layout.addWidget(self._path_label)
        self._missing_note = QLabel(
            "Don't have it? Open the download page, install the Windows version, then press Look Again here.", self
        )
        self._missing_note.setWordWrap(True)
        self._missing_note.setStyleSheet(SECONDARY_TEXT_STYLE)
        layout.addWidget(self._missing_note)

        buttons = QHBoxLayout()
        self._choose_button = QPushButton("Locate Tesseract.exe...", self)
        self._choose_button.setAccessibleDescription(
            "Pick the Tesseract program. Its usual place is the Tesseract-OCR folder in Program Files"
        )
        self._choose_button.clicked.connect(self._on_choose)
        buttons.addWidget(self._choose_button)
        # Beside it, when Tesseract was there before and its file is gone.
        self._missing_exe = QLabel("Missing exe", self)
        self._missing_exe.setStyleSheet(WARNING_TEXT_STYLE + " font-weight: bold;")
        self._missing_exe.hide()
        buttons.addWidget(self._missing_exe)
        self._look_button = QPushButton("Look Again", self)
        self._look_button.setAccessibleDescription("Look for Tesseract in the usual places again, after installing it")
        self._look_button.clicked.connect(self._on_look_again)
        buttons.addWidget(self._look_button)
        self._usual_button = QPushButton("Use the Usual Places", self)
        self._usual_button.setAccessibleDescription("Forget the file you chose and look in the usual places")
        self._usual_button.clicked.connect(self._on_use_usual)
        buttons.addWidget(self._usual_button)
        buttons.addStretch()
        layout.addLayout(buttons)
        links = QHBoxLayout()
        self._download_button = QPushButton("Get Tesseract Page", self)
        self._download_button.setAccessibleDescription("Open the download page for the Windows version of Tesseract")
        self._download_button.clicked.connect(lambda: QDesktopServices.openUrl(QUrl(tesseract_service.DOWNLOAD_PAGE)))
        links.addWidget(self._download_button)
        # Only when there is no Tesseract yet and Windows' installer program is there.
        self._install_button = QPushButton("Install Tesseract...", self)
        self._install_button.setAccessibleDescription("Install Tesseract with Windows' own installer program")
        self._install_button.clicked.connect(self._on_install)
        links.addWidget(self._install_button)
        links.addStretch()
        layout.addLayout(links)
        # Only when it was set up and its file is gone (deleted outside this app): a way to take it off this list.
        remove_row = QHBoxLayout()
        self._remove_button = QPushButton("Remove From Add-ons", self)
        self._remove_button.setAccessibleDescription(
            "Tesseract's file is gone. This takes it off the installed add-ons. Nothing is deleted"
        )
        self._remove_button.clicked.connect(self._on_remove_from_addons)
        remove_row.addWidget(self._remove_button)
        remove_row.addStretch()
        layout.addLayout(remove_row)
        layout.addWidget(section)
        # While its uninstall program runs, looks every few seconds for Tesseract being gone.
        self._watching: str | None = None
        self._watch_ticks = 0
        self._watch_timer = QTimer(self)
        self._watch_timer.setInterval(2000)
        self._watch_timer.timeout.connect(self._watch)
        # While Windows' installer program installs Tesseract.
        self._install_process = None
        self._install_timer = QTimer(self)
        self._install_timer.setInterval(1500)
        self._install_timer.timeout.connect(self._watch_install)
        layout.addStretch()
        self.refresh()

    def refresh(self) -> None:
        exe = tesseract_service.find_exe()
        version = tesseract_service.check(exe) if exe else None
        chosen = tesseract_service.custom_path()
        if exe and version:
            self._status.setText(f"Found: {version}")
            self._path_label.setText(exe + ("  (the file you chose)" if chosen and os.path.normcase(chosen) == os.path.normcase(exe) else ""))
        elif exe:
            self._status.setText("Found a file, but it doesn't work as Tesseract.")
            self._path_label.setText(exe)
        else:
            self._status.setText("Tesseract wasn't found on this computer.")
            self._path_label.setText(f"The file you chose is gone: {chosen}" if chosen else "")
        self._path_label.setVisible(bool(self._path_label.text()))
        installing = self._install_process is not None
        if installing:
            self._status.setText("Installing Tesseract... Windows may ask for permission.")
        can_install = installing or tesseract_service.can_install()
        if not (can_install and not installing) and self._install_button.hasFocus():
            self._choose_button.setFocus()  # About to be disabled or hidden: the focus stays on the page.
        self._install_button.setVisible(can_install)
        self._install_button.setEnabled(not installing)
        self._missing_note.setVisible(not (exe and version))
        missing = not exe and self._prefs.tesseract_was_added()
        self._missing_exe.setVisible(missing)
        if not missing and self._remove_button.hasFocus():
            self._choose_button.setFocus()  # About to be hidden: the focus stays on the page.
        self._remove_button.setVisible(missing)
        self._usual_button.setVisible(bool(chosen))
        self.state_changed.emit()

    def tile_state(self) -> TileState:
        if tesseract_service.find_exe() is not None:
            return TileState("Ready", "on", True)
        if self._prefs.tesseract_was_added():
            # It was set up and its file is gone: it stays among the installed ones, in yellow.
            return TileState("Missing exe", "missing", True)
        return TileState("Not found", "off", False)

    def primary_button(self) -> QWidget:
        return self._choose_button

    def on_opened(self) -> None:
        """Looks again when its panel opens, so a Tesseract installed since is found."""
        before = tesseract_service.find_exe()
        tesseract_service.forget()
        if tesseract_service.find_exe() != before:
            self._prefs.refresh_engines()
            self.changed.emit()
        self.refresh()
        self._section.refresh()

    def confirm_leave(self) -> bool:
        return True

    def _on_remove_from_addons(self) -> None:
        answer = QMessageBox.question(
            self,
            "Remove Tesseract",
            "Take Tesseract off the installed add-ons?\n\nNothing is deleted. It comes back by itself if Tesseract is "
            "installed again.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        self._choose_button.setFocus()  # The button is about to be hidden: the focus stays on the page.
        self._prefs.forget_tesseract()
        self.refresh()
        self.changed.emit()

    def _on_choose(self) -> None:
        # Starts where Tesseract is, or where it is usually installed.
        current = tesseract_service.find_exe()
        usual = os.path.join(os.environ.get("ProgramFiles", "C:\\Program Files"), "Tesseract-OCR")
        start = os.path.dirname(current) if current else usual if os.path.isdir(usual) else os.path.dirname(usual)
        path, _filter = QFileDialog.getOpenFileName(
            self, "Locate Tesseract.exe", start, "Tesseract (tesseract.exe);;All files (*)"
        )
        if not path:
            return
        path = os.path.normpath(path)
        if tesseract_service.check(path) is None:
            QMessageBox.warning(
                self,
                "Tesseract",
                "That file doesn't work as Tesseract.\nPick the tesseract.exe in Tesseract's own folder.",
            )
            return
        self._prefs.set_tesseract_path(path)
        self.refresh()
        self.changed.emit()

    def _on_install(self) -> None:
        answer = QMessageBox.question(
            self,
            "Install Tesseract",
            "Install Tesseract with Windows' own installer program?\n\nIt downloads the Windows build of Tesseract "
            "(by UB Mannheim) and installs it for every program on this computer. Windows will ask for permission: "
            "press Yes there. It takes a minute or two.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        try:
            self._install_process = tesseract_service.start_install()
        except OSError as error:
            QMessageBox.warning(self, "Install Tesseract", f"Couldn't start the installer: {error}")
            return
        self._install_button.setEnabled(False)
        self._choose_button.setFocus()
        self._install_timer.start()
        self.refresh()

    def _watch_install(self) -> None:
        """The installer runs on its own: looks every moment whether it has ended."""
        process = self._install_process
        if process is None or process.poll() is None:
            return
        self._install_timer.stop()
        self._install_process = None
        tesseract_service.forget()
        self._prefs.refresh_engines()
        self.refresh()
        self.changed.emit()
        if tesseract_service.find_exe() is None:
            QMessageBox.warning(
                self,
                "Install Tesseract",
                "Tesseract wasn't installed.\nWindows may have been refused permission. You can also open the download page "
                "and install it yourself, then press Look Again.",
            )

    def _on_look_again(self) -> None:
        tesseract_service.forget()
        self._prefs.refresh_engines()
        self.refresh()
        self.changed.emit()

    def watch_uninstall(self, exe: str) -> None:
        """Tesseract's uninstall program was started (from Manage Add-ons): looks for it being gone."""
        self._watching = exe
        self._watch_ticks = 0
        self._watch_timer.start()

    def _watch(self) -> None:
        """Tesseract is gone (or still there): the uninstall program runs on its own, so this looks again."""
        self._watch_ticks += 1
        tesseract_service.forget()
        if tesseract_service.find_exe() != self._watching or self._watch_ticks >= 450:
            self._watch_timer.stop()
            self._prefs.refresh_engines()
            self.refresh()
            self.changed.emit()

    def _on_use_usual(self) -> None:
        # This button is about to be hidden: the focus moves to one that stays.
        self._choose_button.setFocus()
        self._prefs.set_tesseract_path("")
        self.refresh()
        self.changed.emit()


class AddonsPage(QWidget):
    # Something was installed, updated or uninstalled.
    addons_changed = Signal()
    # Every card has finished a check started by check_for_updates.
    checked = Signal()
    # Whether an add-on needs attention (an update, or something it needs is missing): for the sidebar's yellow dot.
    # "error" (something is missing or broken: red), "update" (yellow) or "" (nothing); red wins over yellow.
    attention_changed = Signal(str)
    # A voice engine's settings were changed (see fill_engine_settings).
    engine_settings_changed = Signal()
    # A translator was made the one in use.
    translator_chosen = Signal()
    # The person pressed Show Me in the note about a layout that has an update.
    layout_updates_requested = Signal()
    # A look at the internet connection ended: whether there is one.
    _connection_checked = Signal(bool)
    # How many bytes all the add-ons take up (see _refresh_total).
    _total_ready = Signal(object)

    # Which online services sit with which kind of add-on (see ONLINE_SERVICES).
    _ONLINE_BY_KIND = {
        addon_service.TRANSLATOR: ("translate", "deepl", "microsoft", "openai", "gemini", "claude", "ollama"),
        addon_service.VOICE_ENGINE: ("voices", "openai_voices", "azure_voices", "elevenlabs_voices"),
        addon_service.OCR_ENGINE: (
            "google_vision", "azure_vision", "ocr_space", "openai_vision", "gemini_vision", "claude_vision", "ollama_vision",
        ),
    }
    # The add-ons that have voice settings.
    _VOICE_SETTINGS = ("piper", "kokoro")

    def __init__(self, parent: QWidget | None = None, ocr: OcrPreferences | None = None) -> None:
        super().__init__(parent)
        # Which OCR engine reads, and its options: each OCR engine's panel shows its part of them.
        self._ocr = ocr or OcrPreferences()
        self._waiting_for = 0
        self._cards: list[AddonCard] = []
        # The cards of the online services, by name (see ONLINE_SERVICES).
        self._online_cards: dict[str, OnlineCard] = {}
        # The voice settings sections, by the add-on they belong to.
        self._engine_settings: dict[str, VoiceEngineSettings] = {}
        # The tiles of each group, in the order they were made, and the grid they sit in.
        self._groups: list[tuple[QWidget, QGridLayout, list[AddonTile]]] = []
        self._placed: dict[int, tuple] = {}
        self._tile_for: dict[QWidget, AddonTile] = {}
        self._relayout_pending = False
        self._refreshing = False

        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        # The two tabs stay where they are while the tiles below them scroll.
        tabs_row = QHBoxLayout()
        tabs_row.setContentsMargins(20, 16, 20, 6)
        # What is set up, and what can still be set up, are told apart by two tabs.
        self._tabs = QTabBar(self)
        self._tabs.addTab("Installed")
        self._tabs.addTab("Available")
        self._tabs.setAccessibleName("Add-ons shown")
        self._tabs.setStyleSheet(TAB_STYLE)
        self._tabs.setDrawBase(False)
        # The two tabs share the whole width.
        self._tabs.setExpanding(True)
        self._tabs.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self._tabs.currentChanged.connect(self._schedule_relayout)
        tabs_row.addWidget(self._tabs)
        outer.addLayout(tabs_row)
        scroll = QScrollArea(self)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        outer.addWidget(scroll)
        self._scroll = scroll
        content = QWidget(scroll)
        scroll.setWidget(content)
        self._content = content
        layout = QVBoxLayout(content)
        layout.setContentsMargins(20, 6, 20, 20)
        layout.setSpacing(10)

        self.first_focus_widget = self._tabs
        self._empty = QLabel(content)
        self._empty.setStyleSheet(SECONDARY_TEXT_STYLE)
        layout.addWidget(self._empty)

        # The add-ons whose panel already glided to their update (see _open_detail).
        self._glided: set = set()

        # Shown only while a layout you downloaded has an update: a note above the OCR engines, with a button to it.
        self._layout_notice = QFrame(content)
        self._layout_notice.setObjectName("layoutUpdateNotice")
        self._layout_notice.setStyleSheet(
            "QFrame#layoutUpdateNotice { background-color: #fff6d6; border: 1px solid #e0b400; border-radius: 6px; }"
        )
        notice_row = QHBoxLayout(self._layout_notice)
        self._layout_notice_label = QLabel("", self._layout_notice)
        self._layout_notice_label.setWordWrap(True)
        self._layout_notice_label.setStyleSheet("background: transparent; color: #000000;")
        notice_row.addWidget(self._layout_notice_label, 1)
        show_me = QPushButton("Show Me", self._layout_notice)
        show_me.setAccessibleDescription("Opens My Layouts at the layout that has an update")
        show_me.clicked.connect(self.layout_updates_requested)
        notice_row.addWidget(show_me)
        self._layout_notice.hide()
        layout.addWidget(self._layout_notice)

        # Bottom of the page, on the Installed tab: how much room the add-ons take (left), and a button to
        # the folder they are kept in (right).
        bottom = QHBoxLayout()
        bottom.setContentsMargins(20, 4, 20, 10)
        self._total_label = QLabel(self)
        self._total_label.setStyleSheet(SECONDARY_TEXT_STYLE)
        bottom.addWidget(self._total_label)
        self._manage_button = QPushButton("Manage Add-ons...", self)
        self._manage_button.setAccessibleDescription(
            "List every installed add-on and what was downloaded for it, to delete what you don't need"
        )
        self._manage_button.clicked.connect(self._open_manage)
        bottom.addWidget(self._manage_button)
        bottom.addStretch()
        self._folder_button = QPushButton("Open Add-ons Folder", self)
        self._folder_button.setAccessibleDescription("Open the folder the add-ons are kept in")
        self._folder_button.clicked.connect(addon_service.open_folder)
        bottom.addWidget(self._folder_button)
        outer.addLayout(bottom)

        # Every card lives in one side panel, which slides in over the page for the tile that was pressed.
        self._detail_panel = AddonDetailPanel(self)
        self._detail_panel.closed.connect(self._on_detail_closed)
        self._ocr.subscribe_view(self._refresh_default_tags)
        self._translator_sections: list[TranslatorUse] = []
        self._translator_cards: dict[str, QWidget] = {}
        self._translation_page: QWidget | None = None
        self._total_ready.connect(self._show_total)
        self._total_busy = False
        self.addons_changed.connect(self._refresh_total)
        self.addons_changed.connect(self.refresh_states)

        # The shared translation engine has no tile: its own part sits inside the panel of each translator that runs on it,
        # and it is one and the same part, so updating it there updates it for all of them.
        self._engine_card = AddonCard(addon_service.source("ctranslate2"), self._detail_panel)
        self._engine_card.changed.connect(self.addons_changed)
        self._engine_card.check_done.connect(self._on_card_checked)
        self._engine_card.state_changed.connect(self._refresh_engine_users)
        self._cards.append(self._engine_card)
        # The engine also has a tile and panel of its own (in Translators), so it can be installed and seen by itself.
        self._engine_tile_card = AddonCard(addon_service.source("ctranslate2"), self._detail_panel)
        self._engine_tile_card.changed.connect(self.addons_changed)
        self._engine_tile_card.check_done.connect(self._on_card_checked)
        self._engine_tile_card.state_changed.connect(self._refresh_engine_users)
        self._detail_panel.add_card(self._engine_tile_card, "Translation Engine")
        self._cards.append(self._engine_tile_card)
        self._engine_box = self._make_engine_box()
        self._engine_box.hide()  # Shown inside a translator's panel only (see _host_engine).
        self._engine_host: AddonCard | None = None

        for kind, label in addon_service.KIND_LABELS.items():
            addons = [addon for addon in addon_service.sources() if addon.kind == kind]
            if not addons:
                continue
            heading = _group_heading(label, content)
            layout.addWidget(heading)
            grid = QGridLayout()
            grid.setHorizontalSpacing(TILE_GAP)
            grid.setVerticalSpacing(TILE_GAP)
            tiles: list[AddonTile] = []
            if kind == addon_service.OCR_ENGINE and ocr_service.WINDOWS_OCR in ocr_service.available_engines():
                # Windows' own OCR comes with Windows: no install, only its settings.
                windows_section = OcrEngineSettings(content, self._ocr, ocr_service.WINDOWS_OCR)
                windows_section.packs_requested.connect(lambda engine, section=windows_section: self._open_packs(engine, section))
                windows_card = BuiltInCard(
                    self._detail_panel,
                    "Reads text with the text recognition that comes with Windows. Nothing to install, and nothing leaves this computer.",
                    "It reads the languages that are installed in Windows. Add more with OCR Language Packs below.",
                    windows_section,
                )
                self._detail_panel.add_card(windows_card, "Windows OCR")
                tiles.append(self._make_tile(content, windows_card, "windows_ocr", "Windows OCR", "Built in with Windows", addon_icons.SERVICE_SITES["windows_ocr"], "Built in", "", ocr_service.WINDOWS_OCR))
            for addon in addons:
                card = AddonCard(addon, self._detail_panel)
                if addon.needs_engine:
                    card.engine_state = self._engine_card.tile_state
                card.changed.connect(self.addons_changed)
                card.check_done.connect(self._on_card_checked)
                if addon.id in self._VOICE_SETTINGS:
                    section = VoiceEngineSettings(card, addon.id, addon.name)
                    section.changed.connect(self.engine_settings_changed)
                    card.set_settings_section(section)
                    self._engine_settings[addon.id] = section
                if addon.id == ocr_service.RAPID_OCR_ADDON_ID:
                    ocr_section = OcrEngineSettings(card, self._ocr, ocr_service.RAPID_OCR)
                    ocr_section.packs_requested.connect(lambda engine, section=ocr_section: self._open_packs(engine, section))
                    card.set_settings_section(ocr_section)
                translator = self._translator_of_addon(addon.id)
                if translator is not None:
                    card.set_settings_section(self._make_translator_section(card, translator))
                self._detail_panel.add_card(card, addon.name)
                self._cards.append(card)
                tiles.append(self._make_tile(content, card, addon.id, addon.name, "No internet needed. Free", addon_service.page_url(addon), "Local", "Free", ocr_service.RAPID_OCR if addon.id == ocr_service.RAPID_OCR_ADDON_ID else None, translator))
            if kind == addon_service.TRANSLATOR:
                engine_source = addon_service.source("ctranslate2")
                engine_tile = self._make_tile(content, self._engine_tile_card, "ctranslate2", "Translation Engine", "", addon_service.page_url(engine_source), "Local", "Free")
                # Never outlined green: it is not a translator in use, it is what the offline ones run on.
                engine_tile.default_check = lambda: False
                self._engine_tile = engine_tile
                tiles.insert(0, engine_tile)
                engine_tile.update_state()
            if kind == addon_service.OCR_ENGINE:
                # Tesseract is installed on the computer by itself: found in the usual places, or chosen.
                tesseract_section = OcrEngineSettings(content, self._ocr, ocr_service.TESSERACT_OCR)
                tesseract_section.packs_requested.connect(lambda engine, section=tesseract_section: self._open_packs(engine, section))
                tesseract_card = TesseractCard(self._detail_panel, self._ocr, tesseract_section)
                tesseract_card.changed.connect(self.addons_changed)
                self._detail_panel.add_card(tesseract_card, "Tesseract")
                self._tesseract_card = tesseract_card
                tiles.append(self._make_tile(
                    content, tesseract_card, "tesseract", "Tesseract", "A free OCR program you install separately",
                    tesseract_service.SOURCE_PAGE, "Local", "Free", ocr_service.TESSERACT_OCR,
                ))
            # The online services have nothing to install, so they aren't add-ons, but they sit with
            # the ones of their kind.
            for service in self._ONLINE_BY_KIND.get(kind, ()):
                info = ONLINE_SERVICES[service]
                online_card = OnlineCard(self._detail_panel, service)
                online_card.changed.connect(self._on_online_changed)
                if info.ocr_engine:
                    online_section = OcrEngineSettings(online_card, self._ocr, info.ocr_engine)
                    online_card.set_settings_section(online_section)
                translator = info.engine if kind == addon_service.TRANSLATOR else None
                online_card.in_use = lambda info=info, translator=translator: bool(
                    (info.ocr_engine and self._ocr.engine == info.ocr_engine)
                    or (translator is not None and translation_service.engine() == translator)
                )
                if translator is not None:
                    online_card.set_settings_section(self._make_translator_section(online_card, translator))
                self._detail_panel.add_card(online_card, _short_name(info.name))
                self._online_cards[service] = online_card
                tiles.append(self._make_tile(content, online_card, service, _short_name(info.name), _online_tag(info), addon_icons.SERVICE_SITES.get(service, ""), _where(info), _cost(info), info.ocr_engine, translator))
            layout.addLayout(grid)
            self._groups.append((heading, grid, tiles))
        layout.addStretch()
        # Starts on what is set up, or on what can be set up when nothing is yet.
        if not any(tile.set_up for _, _, tiles in self._groups for tile in tiles):
            self._tabs.setCurrentIndex(1)
        self._relayout()

        # Slides in over the page from the right, for an OCR engine's language packs.
        self._packs_panel = OcrLanguagePacksPanel(self)
        self._packs_panel.packs_changed.connect(self._ocr.notify_view)
        self._packs_panel.closed.connect(self._on_packs_closed)
        # The section whose Language Packs button opened it, to give the focus back to.
        self._packs_section: OcrEngineSettings | None = None

        # Looks now and then whether there is an internet connection: the online services say so when there is none.
        self._connection_checked.connect(self._on_connection_checked)
        self._was_connected = True
        self._connection_timer = QTimer(self)
        self._connection_timer.setInterval(CONNECTION_CHECK_MS)
        self._connection_timer.timeout.connect(self._check_connection)
        self._connection_timer.start()
        QTimer.singleShot(1500, self._check_connection)
        # Coming back to the app (after deleting an add-on's files in a file manager, say): what is shown is looked at again.
        QGuiApplication.instance().applicationStateChanged.connect(self._on_app_state_changed)

    def _on_app_state_changed(self, state) -> None:
        if state == Qt.ApplicationState.ApplicationActive and self.isVisible():
            self.refresh_states()

    # -- tiles -----------------------------------------------------------------------------------

    @staticmethod
    def _translator_of_addon(addon_id: str) -> str | None:
        """The translator an add-on is, or None when it isn't one."""
        return next((translator for translator, addon in translation_service.ENGINE_ADDONS.items() if addon == addon_id), None)

    def _make_translator_section(self, card, translator: str) -> TranslatorUse:
        section = TranslatorUse(card, translator)
        section.chosen.connect(self.translator_chosen)
        section.chosen.connect(self.refresh_translators)
        self._translator_sections.append(section)
        self._translator_cards[translator] = card
        return section

    def set_translation_page(self, page: QWidget) -> None:
        """The translation settings live inside the panel of the translator in use."""
        self._translation_page = page
        self._place_translation_page()

    def _place_translation_page(self) -> None:
        page = getattr(self, "_translation_page", None)
        if page is None:
            return
        in_use = translation_service.engine()
        hosted = False
        for section in self._translator_sections:
            if section.translator == in_use:
                section.host_page(page)
                hosted = True
            else:
                section.release()
        if not hosted:
            page.hide()

    def ocr_tiles(self) -> list:
        """The tiles of the OCR engines that are on screen, on the Installed tab."""
        self._tabs.setCurrentIndex(0)
        marker = self._tile_for.get(getattr(self, "_tesseract_card", None))
        return [tile for _heading, _grid, tiles in self._groups if marker in tiles for tile in tiles if not tile.isHidden()]

    def open_translator_panel(self) -> None:
        """Opens the panel of the translator in use (where the translation settings are)."""
        card = self._translator_cards.get(translation_service.engine() or "")
        if card is not None:
            self._open_detail(card)

    def refresh_translators(self) -> None:
        """The translator in use, or which are there, changed: every translator panel and tile shows it."""
        for section in self._translator_sections:
            section.refresh()
        self._place_translation_page()
        self._refresh_default_tags()

    def _make_engine_box(self) -> QWidget:
        """The shared engine's part of a translator's panel: a title, the engine's own panel, and who uses it."""
        box = QFrame(self._detail_panel)
        box.setObjectName("engineBox")
        box.setStyleSheet("#engineBox { border: 1px solid #b5b5b5; background-color: #f7f7f7; border-radius: 6px; }")
        column = QVBoxLayout(box)
        column.setContentsMargins(12, 10, 12, 10)
        column.setSpacing(6)
        title = QLabel("Translation Engine", box)
        title.setStyleSheet("font-weight: bold; font-size: 13px; border: none; background: transparent;")
        column.addWidget(title)
        self._engine_card.setParent(box)
        column.addWidget(self._engine_card)
        self._engine_used = QLabel(box)
        self._engine_used.setWordWrap(True)
        self._engine_used.setStyleSheet(SECONDARY_TEXT_STYLE + " border: none; background: transparent;")
        column.addWidget(self._engine_used)
        self._show_engine_users()
        return box

    def _translator_cards_using_engine(self) -> list[AddonCard]:
        return [card for card in self._cards if card is not self._engine_card and card._addon.needs_engine]

    def _show_engine_users(self) -> None:
        names = [card.name for card in self._translator_cards_using_engine() if card._installed_version() is not None]
        self._engine_used.setText(f"Used by: {', '.join(names)}" if names else "No translator uses it yet.")

    def _refresh_engine_users(self) -> None:
        """The engine changed (installed, updated, removed, damaged): every translator that runs on it shows that."""
        self._show_engine_users()
        for card in self._translator_cards_using_engine():
            card._update_buttons()
        self._refresh_engine_tile()

    def _refresh_engine_tile(self) -> None:
        """The engine's tile says what uses it, and the tiles of what runs on it say whether it is installed."""
        tile = getattr(self, "_engine_tile", None)
        if tile is None:
            return
        tile.set_blurb("The engine Argos, Opus-MT and NLLB-200 run on.", lines=2)
        for other in self._tile_for.values():
            if other.engine_check is not None:
                other.update_state()
        tile.update_state()
        self._schedule_relayout()  # The engine may have moved to the other tab.

    def _host_engine(self, card) -> None:
        """Puts the engine's part into the panel of a translator that is about to open."""
        if not (isinstance(card, AddonCard) and card._addon.needs_engine):
            # Another panel opens: the engine's box is hidden, or it would float at the top of the panel (it is a
            # child of the panel until a translator's panel takes it in).
            self._engine_box.hide()
            return
        if self._engine_host is not None and self._engine_host is not card:
            self._engine_host.engine_slot.removeWidget(self._engine_box)
        card.engine_slot.addWidget(self._engine_box)
        self._engine_box.show()
        self._engine_host = card
        self._show_engine_users()

    def refresh_states(self) -> None:
        """Looks again at what is installed: an add-on whose files were deleted outside this app shows that now."""
        # Every card tells the page its state changed: the page looks at all tiles once at the end, not after each card.
        self._refreshing = True
        try:
            for card in self._cards:
                card._update_buttons()
            if hasattr(self, "_tesseract_card"):
                self._tesseract_card.refresh()
        finally:
            self._refreshing = False
        self._show_engine_users()
        self._refresh_engine_tile()
        self.emit_attention()

    def _make_tile(self, parent: QWidget, card, key: str, name: str, tag: str, site: str, where: str, cost: str, ocr_engine: str | None = None, translator: str | None = None) -> AddonTile:
        tile = AddonTile(parent, card, key, name, tag, site, where, cost, BLURBS.get(key, ""))
        if isinstance(card, AddonCard) and card._addon.needs_engine:
            engine_id = card._addon.needs_engine
            tile.engine_check = lambda: addon_service.installed_version(engine_id) is not None
            engine_page = addon_service.page_url(addon_service.source(engine_id))
            tile.engine_icon = lambda: addon_icons.cached_path(engine_id, engine_page)
        if ocr_engine is not None:
            # An OCR engine is tagged while it is the one every read area uses, or while some areas use it.
            tile.default_check = lambda: self._ocr.engine == ocr_engine
            tile.areas_using = lambda: self._ocr.areas_using(ocr_engine)
            tile.update_state()
        elif translator is not None:
            tile.default_check = lambda: translation_service.engine() == translator
            tile.update_state()
        tile.clicked.connect(lambda: self._open_detail(card))
        # The picture can arrive after the panel was opened: the panel's title then gets it too, so it never keeps
        # the gray "No icon" square next to a picture that is there.
        tile._icon_ready.connect(lambda _path: self._on_tile_picture(card, tile))
        card.state_changed.connect(lambda: self._on_card_state_changed(tile))
        self._tile_for[card] = tile
        if key == "ctranslate2":
            self._engine_tile = tile
            # Always grey, and left out once a translator is installed on it (it then shows inside their panels).
            tile.default_check = lambda: False
            tile.switchable = False
            tile.hide_bottom_row()
            tile.hide_when = lambda: addon_service.installed_version("ctranslate2") is not None and bool(
                [c for c in self._translator_cards_using_engine() if c._installed_version() is not None]
            )
            # The translators' tiles show its picture, once it has been fetched.
            tile._icon_ready.connect(lambda _path: self._refresh_engine_tile())
            self._refresh_engine_tile()
        return tile

    def _on_card_state_changed(self, tile: AddonTile) -> None:
        was_set_up = tile.set_up
        tile.update_state()
        if tile.set_up != was_set_up:
            if tile.set_up and self._tabs.currentIndex() == 1:
                # Just installed (or enabled) from the Available list: the view follows it to Installed. (Only this
                # Installed / Available switch; the page itself never changes.)
                self._tabs.setCurrentIndex(0)
            self._schedule_relayout()  # It moves to the other tab.
        if not self._refreshing:
            self.emit_attention()

    def attention_level(self) -> str:
        """"error" when an add-on is missing something or needs a fix (like Tesseract's exe), else "update" when one
        has an update, else "". Red is the worse of the two, so it is the only one shown when there are both."""
        levels = {tile.card.tile_state().level for tile in self._tile_for.values()}
        if levels & {"error", "missing"}:
            return "error"
        return "update" if "update" in levels else ""

    def set_layout_updates(self, names: list[str], go_back: list[str] = ()) -> None:
        """Shows the note above the OCR engines that says which downloaded layouts have an update, and which have a version that was
        withdrawn (hidden when there are none)."""
        if not names and not go_back:
            self._layout_notice.hide()
            return

        def listed(items) -> str:
            return ", ".join(items[:3]) + (f" and {len(items) - 3} more" if len(items) > 3 else "")

        words = []
        if len(names) == 1:
            words.append(f"A new update for the layout {listed(names)} is available. Update it in My Layouts, under Downloaded.")
        elif names:
            words.append(f"New updates for the layouts {listed(names)} are available. Update them in My Layouts, under Downloaded.")
        if go_back:
            words.append(f"The developer found a problem in the version you have of: {listed(list(go_back))}. See My Layouts, under Downloaded.")
        self._layout_notice_label.setText(" ".join(words))
        self._layout_notice.show()

    def emit_attention(self) -> None:
        self.attention_changed.emit(self.attention_level())

    def _refresh_default_tags(self) -> None:
        """The OCR engine that reads every area changed: its tile gets the tag, the others lose it."""
        for tile in self._tile_for.values():
            if tile.default_check is not None:
                tile.update_state()

    def _schedule_relayout(self) -> None:
        if not self._relayout_pending:
            self._relayout_pending = True
            QTimer.singleShot(0, self._relayout)

    def _columns(self) -> int:
        """As many tiles in a row as fit, up to five."""
        return max(1, min(TILE_COLUMNS, (self._available_width() + TILE_GAP) // (TILE_MIN_WIDTH + TILE_GAP)))

    def _available_width(self) -> int:
        # The page's own width (the scrolled area's grows with its tiles) less the side margins and a scroll bar.
        return self.width() - 40 - self._scroll.verticalScrollBar().sizeHint().width()

    def _relayout(self) -> None:
        """Shows the tiles of the chosen tab (Installed or Available) in rows, each group under its
        heading, the tiles filling the width. The Tab order follows what is on screen."""
        self._relayout_pending = False
        columns = self._columns()
        installed_tab = self._tabs.currentIndex() == 0
        width = min(TILE_MAX_WIDTH, max(TILE_MIN_WIDTH, (self._available_width() - TILE_GAP * (columns - 1)) // columns))
        every = [tile for _, _, tiles in self._groups for tile in tiles if not tile.is_left_out()]
        installed = sum(1 for tile in every if tile.set_up)
        self._tabs.setTabText(0, f"Installed ({installed})")
        self._tabs.setTabText(1, f"Available ({len(every) - installed})")
        self._folder_button.setVisible(installed_tab)
        self._total_label.setVisible(installed_tab)
        self._manage_button.setVisible(installed_tab)
        shown_total = 0
        previous: QWidget = self._tabs
        for heading, grid, tiles in self._groups:
            # The ones that come with the app, then the ones that work on this computer, then the online ones (each keeps its order).
            shown = sorted((tile for tile in tiles if tile.set_up == installed_tab and not tile.is_left_out()), key=lambda tile: ("Built in", "Local").index(tile._where) if tile._where in ("Built in", "Local") else 2)
            shown_total += len(shown)
            signature = (columns, width, installed_tab, tuple(id(tile) for tile in shown))
            if self._placed.get(id(grid)) != signature:
                self._placed[id(grid)] = signature
                for tile in tiles:
                    if tile.hasFocus() and tile not in shown:
                        self._tabs.setFocus()  # It is about to be hidden: the focus must not fall to the sidebar.
                    grid.removeWidget(tile)
                    tile.setVisible(False)
                for position, tile in enumerate(shown):
                    tile.setFixedWidth(width)
                    grid.addWidget(tile, position // columns, position % columns)
                    tile.show()
                for column in range(columns + 1):
                    grid.setColumnStretch(column, 0)
                grid.setColumnStretch(columns, 1)  # An empty column soaks up the rest, so tiles stay left.
            heading.setVisible(bool(shown))
            for tile in shown:
                QWidget.setTabOrder(previous, tile)
                previous = tile
        QWidget.setTabOrder(previous, self._folder_button)
        if shown_total:
            self._empty.hide()
        else:
            self._empty.setText(
                "Nothing is set up yet. Open the Available tab to pick something." if installed_tab else "Everything is set up."
            )
            self._empty.show()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._detail_panel.fit_to_page()
        self._packs_panel.fit_to_page()
        if self._translation_page is not None:
            self._translation_page.fit_panel()
        self._schedule_relayout()

    def _refresh_total(self) -> None:
        if self._total_busy:
            return
        self._total_busy = True

        def work() -> None:
            self._total_ready.emit(addon_service.total_installed_size())

        threading.Thread(target=work, daemon=True).start()

    def _show_total(self, size: int) -> None:
        self._total_busy = False
        self._total_label.setText(f"Add-ons & Packages: {_format_size(size)}")

    def showEvent(self, event) -> None:
        super().showEvent(event)
        self._refresh_total()
        for card in self._online_cards.values():
            card.refresh()  # What was used since the page was last seen.
        self.refresh_states()
        self._schedule_relayout()

    # -- the panel of a tile -----------------------------------------------------------------------

    def _open_detail(self, card) -> None:
        # The page behind is switched off while the panel is open, so Tab and screen
        # readers stay inside the panel.
        self._content.setEnabled(False)
        self._host_engine(card)
        # A tile with the yellow dot leads to its "Update Available" line.
        # The panel glides to its "Update Available" line the first time only: later visits just open (it would scroll every time).
        self._glided = {done for done in self._glided if done.tile_state().level == "update"}
        line = None
        if card.tile_state().level == "update" and card not in self._glided:
            self._glided.add(card)
            # An add-on that runs on the translation engine shows the update of the engine, inside its own panel.
            on_engine = isinstance(card, AddonCard) and card._addon.needs_engine
            line = self._engine_card._badge if on_engine else getattr(card, "_badge", None)
        self._detail_panel.slide_in(card, self._tile_for[card].picture, to_update=line)
        if isinstance(card, AddonCard):
            card.ensure_versions()  # A first install can then pick any version, the newest too.
        if line is not None and line is self._engine_card._badge:
            self._detail_panel.focus_widget = self._engine_card.primary_button()  # Its Update button, to press right away.

    def _on_tile_picture(self, card, tile: AddonTile) -> None:
        if self._detail_panel.card is card and tile.picture is not None:
            self._detail_panel.set_title_picture(tile.picture)

    def _on_detail_closed(self) -> None:
        self._content.setEnabled(True)
        card = self._detail_panel.card
        if card is not None:
            tile = self._tile_for[card]
            # It may have moved to the other tab (installed, or uninstalled): the tab bar then gets the focus.
            (tile if tile.isVisibleTo(self) else self._tabs).setFocus()

    def _beside_detail(self, opening: bool) -> None:
        """A panel opening over the tile's panel switches it off, and back on when it closes. With none
        open under it, the page is switched off or on instead."""
        if self._detail_panel.isVisible() and not self._detail_panel._closing:
            self._detail_panel.setEnabled(not opening)
        else:
            self._content.setEnabled(not opening)

    # -- voice engine settings ---------------------------------------------------------------

    def apply_engine_settings(self, settings: AppSettings) -> None:
        for section in self._engine_settings.values():
            section.apply_settings(settings)

    def fill_engine_settings(self, settings: AppSettings) -> None:
        for section in self._engine_settings.values():
            section.fill_settings(settings)

    # -- OCR language packs ------------------------------------------------------------------------

    def _open_packs(self, engine: str, section: OcrEngineSettings) -> None:
        self._packs_section = section
        self._beside_detail(True)
        self._packs_panel.slide_in(engine)

    def _on_packs_closed(self) -> None:
        self._beside_detail(False)
        if self._packs_section is not None:
            self._packs_section.focus_packs_button()

    def _open_manage(self) -> None:
        dialog = ManageAddonsDialog(self)
        dialog.changed.connect(self.addons_changed)
        dialog.keys_changed.connect(self._on_online_changed)
        dialog.tesseract_uninstall_started.connect(self._tesseract_card.watch_uninstall)
        dialog.exec()
        for card in self._cards:
            card.refresh_size()
        self._refresh_total()
        self._manage_button.setFocus()

    def usage_reminder(self) -> tuple[list[tuple[str, str | None, str]], list[str]] | None:
        """For the reminder at start: the online services that are enabled and remind (name, the address of their
        billing page, or usage page when there is none, and the button's words), and the names of the ones that are
        not enabled. None when no enabled service reminds."""
        enabled, others = [], []
        for card in self._online_cards.values():
            if card._info.local:
                continue
            name = _short_name(card._info.name)
            if not card._is_on():
                others.append(name)
            elif usage_reminders.reminds(card.service):
                links = card.setup.usage_links()
                chosen = next((link for link in links if "Billing" in link[0]), links[0] if links else None)
                if chosen is None:
                    enabled.append((name, None, ""))
                else:
                    text = "Open Billing" if "Billing" in chosen[0] else "Open Usage"
                    enabled.append((name, chosen[1], page_label(text, chosen[1]) if "Billing" in text else text))
        return (enabled, others) if enabled else None

    def _check_connection(self) -> None:
        def work() -> None:
            self._connection_checked.emit(connectivity.check())

        threading.Thread(target=work, daemon=True).start()

    def _on_connection_checked(self, connected: bool) -> None:
        if connected == self._was_connected:
            return
        self._was_connected = connected
        for card in self._online_cards.values():
            card.refresh()
        if not connected and any(card.offline() and card.in_use() for card in self._online_cards.values()):
            text = "No internet connection. The online service in use can't work. Enable another one in the Add-ons tab."
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, text))

    def _on_online_changed(self) -> None:
        """A key, or whether the voices are on, changed: every card, and everything that listens for
        add-ons, update."""
        for card in self._online_cards.values():
            card.refresh()
        self.refresh_translators()
        self.addons_changed.emit()

    def all_checks_worked(self) -> bool:
        return all(card.check_worked() for card in self._cards)

    def names_with_updates(self) -> list[str]:
        """The names of what has an update, each once. The shared translation engine (it has two cards) is said together with
        the installed add-ons that run on it: "Translation Engine for Argos Translate and Opus-MT"."""
        names: list[str] = []
        for card in self._cards:
            if card.has_update() and card.name not in names:
                names.append(card.name)
        engine = self._engine_card.name
        if engine in names:
            users = [
                card.name
                for card in self._cards
                if isinstance(card, AddonCard) and card._addon.needs_engine and card._installed_version()
            ]
            names = [name for name in names if name != engine and name not in users]
            if users:
                joined = users[0] if len(users) == 1 else ", ".join(users[:-1]) + f" and {users[-1]}"
                names.insert(0, f"{engine} for {joined}")
            else:
                names.insert(0, engine)
        return names

    def update_lines(self) -> list[str]:
        """What has an update, one line each as "- Name: 1.0 -> 1.1" (a library of an add-on that has a newer version is a line
        under it), for the update window. The shared translation engine is named with the add-ons that run on it, like
        names_with_updates."""
        labels = {}
        engine = self._engine_card.name
        for name in self.names_with_updates():
            if name == engine or name.startswith(f"{engine} for "):
                labels[engine] = name
        lines: list[str] = []
        for card in self._cards:
            if not card.has_update() or not isinstance(card, AddonCard) or card._addon.needs_engine:
                continue
            name = labels.get(card.name, card.name)
            installed, newest = card._installed_version(), card._releases[0].version if card._releases else ""
            if installed and newest and card._update_available(installed):
                lines.append(f"- **{name}**: {installed} \u2192 {newest}")
            else:
                lines.append(f"- **{name}**")
            if card._pinned and card._newest_parts:
                lines += [f"    - {library}: {have} \u2192 {new}" for library, have, new in addon_service.newer_part_changes(card._addon.id, card._newest_parts)]
        shown = {line.split("**")[1] for line in lines if line.startswith("- **")}
        # Add-ons that have an update only through the engine they run on (no card line of their own): by name.
        lines += [f"- **{name}**" for name in self.names_with_updates() if name not in shown]
        return lines

    def check_for_updates(self) -> None:
        started = [card for card in self._cards if card.start_check()]
        self._waiting_for = len(started)
        if not started:
            self.checked.emit()

    def _on_card_checked(self) -> None:
        if self._waiting_for > 0:
            self._waiting_for -= 1
            if self._waiting_for == 0:
                self.checked.emit()
                self.emit_attention()

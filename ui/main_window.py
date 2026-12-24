"""The main window: the sidebar of tabs, the pages, the File menu, and the saving and loading of settings and layouts."""
import html
import json
import logging
import os
import tempfile
import dataclasses
import threading
import time
from collections.abc import Callable
from datetime import date

import shiboken6
from PySide6.QtCore import QEvent, QPointF, QSize, Qt, QTimer, Signal, QVariantAnimation
from PySide6.QtGui import QColor, QFont, QFontMetrics, QGuiApplication, QKeySequence, QPainter, QShortcut
from PySide6.QtWidgets import (
    QApplication,
    QDialog,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QDoubleSpinBox,
    QLineEdit,
    QListWidget,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QStackedWidget,
    QStyle,
    QStyledItemDelegate,
    QStyleOptionViewItem,
    QSpinBox,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from constants import APP_TITLE, APP_VERSION, MY_LAYOUTS_DIR
from services.automation import read_service, selected_text_service
from services.layouts import download_counter, layout_catalog_service, layout_guard_service, layout_library_service, layout_service, layout_update_merge_service
from services.speech import kokoro_service, piper_service
from services.system import app_settings_service, app_update_service, self_update_service, support_reminder_service, system_report, web
from services.translation import translation_service
from services.hotkeys.hotkey_service import HotkeyService
from services.system.app_settings_service import AppSettings
from services.layouts.layout_service import LayoutSnapshot
from services.automation.scan_history_service import ScanHistory
from services.automation.automation_service import Automations
from services.ocr import ocr_service
from services.ocr.ocr_service import recognize_text
from services.automation.screen_capture_service import capture_region
from services.automation.text_filter_service import TextFilters, TextFilterSettings
from services.automation.text_replacement_service import TextReplacements
from services.speech.tts_service import TtsService
from ui.constants import SCROLL_DELAY_MS, TAB_COLUMN_WIDTH
from ui.addons.first_ocr_choice_dialog import FirstOcrChoiceDialog
from ui.addons.addons_page import AddonsPage
from ui.addons.ocr_language_guard import OcrLanguageGuard
from ui.help.help_info_page import HelpInfoPage
from ui.layouts.fit_layout_dialog import FitLayoutDialog, main_screen_index, matches_this_computer, this_computer_screens
from ui.layouts.layout_tab_pages import LayoutTabPage
from ui.layouts.layout_drop import ask_to_move
from ui.help.how_to_use_window import HowToUseWindow
from ui.hotkeys.hotkey_button import enable_live_key_feedback
from ui.read_areas.read_areas_page import ReadAreasPage
from ui.read_areas.scan_history_page import REPEAT_HOTKEY_NAME, ScanHistoryPage
from ui.widgets.separators import build_vertical_separator
from ui.settings.settings_page import SettingsPage
from ui.voices.voice_manager_page import VoiceManagerPage
from ui.automations.automations_page import AutomationsPage
from ui import window_memory
from ui.tray import Tray
from ui.help.debug_window import DebugWindow
from ui.automations.refused_pictures_dialog import RefusedPicturesDialog
from ui.text_rules.text_filters_page import TextFiltersPage
from ui.text_rules.text_rules_page import TextRulesPage
from ui.addons.translation_page import TranslationPage
from ui.read_areas.auto_read_area_row import AutoReadAreaRow
from ui.settings.hotkeys_panel import HotkeyEntry
from ui.settings.app_update_dialog import AppUpdateDialog
from ui.first_start_dialog import FirstStartDialog
from ui.guided_tour_dialog import GuidedTourDialog
from ui.help import guides
from ui.widgets.coach_marks import flash
from ui.support_dialogs import SupportReminderDialog
from ui.settings.updates_found_dialog import UpdatePart, UpdatesFoundDialog
from ui.addons.usage_reminder_dialog import UsageReminderDialog
from ui.text_rules.text_replacement_page import TextReplacementPage
from ui.read_areas.layout_status import LayoutStatus

LAYOUT_FILE_FILTER = "GameTextReader Layout (*.json)"
# How often the Save button checks for unsaved changes.
UNSAVED_CHECK_MS = 500

MAIN_TAB_NAMES = [
    "My Layouts",
    "Read Areas",
    "Scan History",
    "Text Rules",
    "Automations",
]

BOTTOM_TAB_NAMES = [
    "Layout Browser",
    "Voice Manager",
    "Add-ons",
    "Settings",
    "Help & Info",
]

TAB_NAMES = MAIN_TAB_NAMES + BOTTOM_TAB_NAMES

# What each numpad key is called by the hotkeys, for the movement key it turns into while Num Lock is off.
NUMPAD_MOVES = {
    Qt.Key.Key_Insert: "num 0", Qt.Key.Key_End: "num 1", Qt.Key.Key_Down: "num 2", Qt.Key.Key_PageDown: "num 3",
    Qt.Key.Key_Left: "num 4", Qt.Key.Key_Clear: "num 5", Qt.Key.Key_Right: "num 6", Qt.Key.Key_Home: "num 7",
    Qt.Key.Key_Up: "num 8", Qt.Key.Key_PageUp: "num 9", Qt.Key.Key_Delete: "num .",
}

# A picture for each tab, shown before or after its name when the setting is on (they are emoji).
TAB_ICONS = {
    "Read Areas": "\U0001F50D",
    "Scan History": "\U0001F552",
    "Text Rules": "\U0001F9F9",
    "Automations": "⚙️",
    "Voice Manager": "\U0001F50A",
    "My Layouts": "\U0001F4C2",
    "Layout Browser": "🖼️",
    "Add-ons": "\U0001F9E9",
    "Settings": "\U0001F39B️",
    "Help & Info": "\u2139\ufe0f",
}
ICON_FONTS = ["Segoe UI Emoji", "Apple Color Emoji", "Noto Color Emoji"]
ICON_ROLE = Qt.ItemDataRole.UserRole + 5
# Set on a tab that has something to tell: a yellow dot after its name.
ALERT_ROLE = Qt.ItemDataRole.UserRole + 6
ALERT_COLOR = "#e0b400"
ALERT_ERROR_COLOR = "#c62828"
# Set for a moment on a tab when something was triggered in it: a blue dot after its name.
BLINK_ROLE = Qt.ItemDataRole.UserRole + 7
BLINK_COLOR = "#1a73e8"
BLINK_MS = 600


# A few words a screen reader says after each tab's name, saying what the tab is for.
TAB_DESCRIPTIONS = {
    "Read Areas": "Areas you read",
    "Scan History": "What was read",
    "Text Rules": "Filters and replacements",
    "Automations": "Combos and triggers",
    "Voice Manager": "Choose your voices",
    "My Layouts": "Pick a layout to open",
    "Layout Browser": "Layouts shared by others",
    "Add-ons": "Engines and models",
    "Settings": "How the app works",
    "Help & Info": "Help and about",
}


# The tabs that light up in the blue of the open tab, once, when a layout is opened.
LAYOUT_TAB_NAMES = ("Read Areas", "Scan History", "Text Rules", "Automations")
FLASH_ROLE = Qt.ItemDataRole.UserRole + 40  # How strong that light is on a tab now, 0 to 255.
FLASH_MS = 700


class _TabDelegate(QStyledItemDelegate):
    """Draws a tab as its name in larger text, and a small picture (when the setting is on) at the left or right edge."""

    def __init__(self, parent) -> None:
        super().__init__(parent)
        # "left", "right", or "" for no picture.
        self.icon_side = ""

    def paint(self, painter, option, index) -> None:
        item = QStyleOptionViewItem(option)
        self.initStyleOption(item, index)
        name = item.text
        icon = index.data(ICON_ROLE) if self.icon_side else ""
        item.text = ""
        widget = item.widget
        (widget.style() if widget else QApplication.style()).drawControl(
            QStyle.ControlElement.CE_ItemViewItem, item, painter, widget
        )
        light = index.data(FLASH_ROLE)
        if light:
            painter.fillRect(item.rect.adjusted(0, 0, 0, -1), QColor(204, 228, 247, int(light)))  # The open tab's blue.
        rect = item.rect.adjusted(8, 3, -8, -3)
        painter.save()
        painter.setPen(item.palette.text().color())
        if icon:
            picture_font = QFont()
            picture_font.setFamilies(ICON_FONTS)
            picture_font.setPixelSize(ICON_SIZE)
            painter.setFont(picture_font)
            align = Qt.AlignmentFlag.AlignLeft if self.icon_side == "left" else Qt.AlignmentFlag.AlignRight
            painter.drawText(rect, Qt.AlignmentFlag.AlignVCenter | align, icon)
            if self.icon_side == "left":
                rect.setLeft(rect.left() + ICON_SIZE + ICON_GAP)
            else:
                rect.setRight(rect.right() - ICON_SIZE - ICON_GAP)
        name_font = QFont(item.font)
        if item.font.pointSizeF() > 0:
            name_font.setPointSizeF(item.font.pointSizeF() + 3)
        painter.setFont(name_font)
        elided = QFontMetrics(name_font).elidedText(name, Qt.TextElideMode.ElideRight, rect.width())
        painter.drawText(rect, Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, elided)
        alert = index.data(ALERT_ROLE)
        if alert:
            # A dot just after the name (red when something is missing, else yellow), level with the middle of its
            # capital letters.
            size = 9
            metrics = QFontMetrics(name_font)
            x = rect.left() + metrics.horizontalAdvance(elided) + 8
            baseline = rect.center().y() - metrics.height() / 2 + metrics.ascent()
            middle = baseline - metrics.capHeight() / 2
            painter.setRenderHint(QPainter.RenderHint.Antialiasing)
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(ALERT_ERROR_COLOR if alert == "error" else ALERT_COLOR))
            painter.drawEllipse(QPointF(x + size / 2, middle), size / 2, size / 2)
        if index.data(BLINK_ROLE):
            # A short blue dot: something was triggered in this tab (after the alert dot, when there is one).
            size = 9
            metrics = QFontMetrics(name_font)
            x = rect.left() + metrics.horizontalAdvance(elided) + 8 + (size + 5 if alert else 0)
            baseline = rect.center().y() - metrics.height() / 2 + metrics.ascent()
            painter.setRenderHint(QPainter.RenderHint.Antialiasing)
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(BLINK_COLOR))
            painter.drawEllipse(QPointF(x + size / 2, baseline - metrics.capHeight() / 2), size / 2, size / 2)
        painter.restore()


TAB_ROW_HEIGHT = 40
ICON_SIZE = 13  # The tab's picture, in pixels, and the space between it and the name.
ICON_GAP = 10
# The events MainWindow.eventFilter does something with; the rest go by untouched.
_WATCHED_EVENT_TYPES = frozenset(
    {
        QEvent.Type.DragEnter,
        QEvent.Type.DragMove,
        QEvent.Type.Drop,
        QEvent.Type.Show,
        QEvent.Type.Hide,
        QEvent.Type.WindowActivate,
        QEvent.Type.WindowDeactivate,
        QEvent.Type.FocusIn,
        QEvent.Type.KeyPress,
        QEvent.Type.MouseButtonPress,
    }
)
# The window's starting height, in real screen pixels.
START_HEIGHT_PIXELS = 70 + 10 * TAB_ROW_HEIGHT + 125  # Room for all ten tabs in the sidebar, and a little more.
SIDEBAR_BACKGROUND = "white"


class MainWindow(QMainWindow):
    # The voice update check ended: its result (or None) and an error message (or "").
    _voice_check_done = Signal(object, str)
    _app_check_done = Signal(object, str)
    _layout_check_done = Signal(object, str)  # The layouts with a newer version (or None) and an error message (or "").

    def __init__(self, on_progress=None) -> None:
        """on_progress(percent, text): told how far the start has come, for the loading picture."""
        super().__init__()
        self._report_progress = on_progress or (lambda percent, text: None)
        # What an update check in progress is still waiting for, and what it has found.
        self._update_waiting: set[str] = set()
        self._update_found: dict[str, str] = {}
        self._update_announce = False
        # The dot after the Add-ons tab: what the add-ons say, and the downloaded layouts that have an update.
        self._addons_alert_level = ""
        self._layout_updates: dict = {}  # Downloaded layouts with a newer version: path key -> (version you have, newest entry).

        self.setWindowTitle(f"{APP_TITLE} v{APP_VERSION}")
        # A layout file dragged onto the window loads it (see eventFilter).
        self.setAcceptDrops(True)
        # About START_HEIGHT_PIXELS real screen pixels tall, whatever the
        # display scaling (Qt sizes are scaled up by it).
        scaling = self.screen().devicePixelRatio()
        self.resize(1000, round(START_HEIGHT_PIXELS / scaling))

        self._report_progress(30, "Starting hotkeys and voices")
        self.hotkey_service = HotkeyService()
        self.tts_service = TtsService()
        self.scan_history = ScanHistory()
        self.text_replacements = TextReplacements()
        # Until a layout is loaded: no rules.
        self.text_replacements.load_dict({"rules": []})
        self.text_filters = TextFilters()
        self.automations = Automations()
        self._pending_merge = None  # A merge that is open here and not saved yet (a PendingMerge).
        # App-wide settings (hotkeys like Stop, Pause and Master, volume, OCR engine) live in their own file, never in a layout:
        # a layout can not change them. The first time there is no file yet, so it is written once the window is up.
        self._settings_need_seeding = not app_settings_service.settings_file_exists()
        self.app_settings = app_settings_service.load_settings()
        # No OCR engine was ever chosen: asked once, when the window is up.
        self._ocr_not_chosen = self.app_settings.ocr_engine is None
        # An earlier build kept the last layout's path in a file of its own.
        if app_settings_service.take_over_old_layout_path(self.app_settings):
            self._settings_need_seeding = True
        # Every window opens where and as big as it was last time; the places are kept in the settings.
        window_memory.attach(self.app_settings.window_geometry, lambda: app_settings_service.save_settings(self.app_settings))
        window_memory.remember(self, "main")
        Tray(self)  # Minimizing goes to the system tray.
        # Every hotkey button in the app bolds its keys while they're held.
        enable_live_key_feedback(self.hotkey_service)
        self.current_layout_path: str | None = None
        # The screen the current layout is for (see LayoutSnapshot.screen); None: this one.
        self._layout_keys: dict | None = None
        self._layout_screen: dict | None = None
        self._update_alert_level = ""  # What the last update check says for the Settings tab's dot: "", "update" or "error".
        self._screens_alert = False  # The screens are not the ones that were known.

        central = QWidget(self)
        self.setCentralWidget(central)

        root_layout = QVBoxLayout(central)
        root_layout.setContentsMargins(0, 0, 0, 0)
        root_layout.setSpacing(0)

        self._debug_window: DebugWindow | None = None
        self._how_to_use: HowToUseWindow | None = None
        self._guide = None  # The start guide that is up (ui/help/guides.py).
        self.layouts_made = 0  # For the start guide: how many times New Layout and Save have gone through.
        self.saves = 0
        self._build_file_menu()
        # The loaded layout's name, shown on the Read Areas tab (see below).
        self.layout_status = LayoutStatus(self)

        body = QWidget(central)
        body_layout = QHBoxLayout(body)
        body_layout.setContentsMargins(0, 0, 0, 0)
        body_layout.setSpacing(0)
        root_layout.addWidget(body, 1)

        page_stack = self._build_page_stack()
        body_layout.addWidget(self._build_sidebar())
        body_layout.addWidget(build_vertical_separator(body))
        body_layout.addWidget(page_stack, 1)

        # Without this, keyboard/Narrator users can Tab through the top bar and
        # sidebar and then loop straight back to the top instead of ever reaching
        # the page content, since QStackedWidget's current page never got linked
        # into the main tab chain on its own.
        self.setTabOrder(self.bottom_tab_list, self.page_stack)

        for i in range(self.page_stack.count()):
            entry_widget = getattr(self.page_stack.widget(i), "first_focus_widget", None)
            if entry_widget is not None:
                entry_widget.installEventFilter(self)

        # Every window opening or closing, app-wide, for "Turn Off Hotkeys
        # While Pop-up and Additional Settings Windows Are Open".
        QApplication.instance().installEventFilter(self)
        # Where the focus was just before it moved, to tell a tab chosen from the sidebar from the
        # focus falling there (see _focus_fell_to_sidebar).
        self._previous_focus: QWidget | None = None
        QApplication.instance().focusChanged.connect(self._remember_focus)
        self._report_progress(85, "Applying your settings")
        self._apply_app_settings()
        self.settings_page.changed.connect(self._save_app_settings)
        self.settings_page.screens_changed.connect(self._on_screens_changed)
        self.settings_page.stop_requested.connect(self._stop_reading)
        self.settings_page.pause_requested.connect(lambda: read_service.toggle_pause(self.tts_service))
        self.settings_page.area_editor_requested.connect(self.read_areas_page._on_edit_read_areas_clicked)
        self.settings_page.hotkey_entries = self._hotkey_entries
        self.settings_page.changed.connect(self.read_areas_page.refresh_always_translate)
        self.settings_page.check_updates_requested.connect(lambda: self._run_update_checks(True, True, True, True, announce=True))
        self._latest_found: list = []
        self._voices_update_seen = False
        self.settings_page.updates_seen.connect(self._on_updates_seen)
        self.settings_page.latest_changes_requested.connect(self._show_latest_changes)
        self.addons_page.checked.connect(self._on_addons_checked)
        self.addons_page.engine_settings_changed.connect(self._on_engine_settings_changed)
        self.addons_page.attention_changed.connect(self._show_addons_alert)
        self.addons_page.layout_updates_requested.connect(self._show_layout_updates)
        QTimer.singleShot(1500, self.addons_page.emit_attention)  # Once the tiles know their state.
        self._voice_check_done.connect(self._on_voices_checked)
        self._app_check_done.connect(self._on_app_checked)
        self._layout_check_done.connect(self._on_layouts_checked)
        self.scan_history_page.repeat_hotkey_changed.connect(lambda _: self._save_app_settings())

        self._layout_flash: QVariantAnimation | None = None
        last_path = self.app_settings.last_layout_path
        if last_path and os.path.exists(last_path):
            if layout_guard_service.crashed_with(last_path):
                QTimer.singleShot(0, lambda: self._ask_about_crashing_layout(last_path))  # Once the window is up.
            else:
                self._report_progress(92, "Loading your layout")
                self._open_last_layout(last_path, silent=True)
        if self._settings_need_seeding:
            self._settings_need_seeding = False
            self._save_app_settings()

        # Unsaved-changes tracking: the layout as last loaded or saved,
        # compared against the current one. Checked on a short timer rather
        # than wired into every control that could change something, so
        # nothing can be missed; it's cheap for a layout's size.
        if self.current_layout_path is None:
            self._mark_saved()
        self.text_replacement_page.layout_changed.connect(self._update_save_button)
        self._unsaved_check_timer = QTimer(self)
        self._unsaved_check_timer.timeout.connect(self._update_save_button)
        self._unsaved_check_timer.start(UNSAVED_CHECK_MS)
        self._report_progress(100, "Done")
        self._blink_until: dict[str, float] = {}  # Tab name -> until when its blue dot shows after a trigger.
        self._activity_dot_timer = QTimer(self)
        self._activity_dot_timer.setInterval(200)
        self._activity_dot_timer.timeout.connect(self._refresh_activity_dots)
        self._activity_dot_timer.start()
        self._first_start_open = False
        self._update_file_to_install: str | None = None  # The new program file, while the program closes to be updated.
        QTimer.singleShot(300, self._startup_dialogs)
        self.app_settings.launch_count += 1
        app_settings_service.save_settings(self.app_settings)  # So the count of starts is kept even when nothing else is changed.
        QTimer.singleShot(4500, self._support_reminder_tick)  # At start, after the other start-up windows.
        QTimer.singleShot(2500, self._show_usage_reminder)
        self._update_save_button()
        # A moment after the window is up, so starting never waits on the internet.
        QTimer.singleShot(1500, self._startup_update_checks)
        QTimer.singleShot(0, self._log_system_report)

    def _on_addons_changed(self) -> None:
        self.translation_page.engines_changed()
        self._update_translation_status()
        if not piper_service.is_installed():
            piper_service.unload()
        if not kokoro_service.is_installed():
            kokoro_service.unload()

    # -- update checks ---------------------------------------------------------------------

    def _startup_update_checks(self) -> None:
        self._run_update_checks(
            self.app_settings.auto_check_app_updates,
            self.app_settings.auto_check_addon_updates,
            self.app_settings.auto_check_voice_updates,
            self.app_settings.auto_check_layout_updates,
            announce=False,
        )

    def _run_update_checks(self, app: bool, addons: bool, voices: bool, layouts: bool, announce: bool) -> None:
        """Looks for a newer version of the app and/or newer add-ons and/or voices in the background. The answer shows
        beside each check box in Settings, on the add-on cards and in Download or Add Voices."""
        if self._update_waiting or not (app or addons or voices or layouts):
            return
        self._update_announce = announce
        self._update_found = {}
        self._update_waiting = {name for name, wanted in (("app", app), ("addons", addons), ("voices", voices), ("layouts", layouts)) if wanted}
        self.settings_page.set_update_status("Checking for updates...", checking=tuple(
            title for title, wanted in (("GameTextReader", app), ("Add-ons", addons), ("Voices", voices), ("Layouts", layouts)) if wanted))
        if app:
            def check_app() -> None:
                try:
                    result = app_update_service.check()
                except OSError as error:
                    self._app_check_done.emit(None, f"Couldn't check{web.explain(error)}. Check your internet connection.")
                    return
                self._app_check_done.emit(result, "")

            threading.Thread(target=check_app, daemon=True).start()
        if layouts:
            def check_layouts() -> None:
                try:
                    found = layout_catalog_service.updates_for(layout_catalog_service.load_index())
                except OSError as error:
                    self._layout_check_done.emit(None, f"Couldn't check{web.explain(error)}. Check your internet connection.")
                    return
                self._layout_check_done.emit(found, "")

            threading.Thread(target=check_layouts, daemon=True).start()
        if addons:
            self.addons_page.check_for_updates()
        if voices:
            def work() -> None:
                results, errors = [], []
                for engine, check in (("Piper", piper_service.check_for_voice_updates), ("Kokoro", kokoro_service.check_for_voice_updates)):
                    if engine == "Kokoro" and not kokoro_service.is_installed():
                        continue
                    try:
                        results.append((engine, check()))
                    except OSError as error:
                        errors.append(str(error))
                if not results:
                    self._voice_check_done.emit(None, errors[0] if errors else "")
                    return
                self._voice_check_done.emit(results, "")

            threading.Thread(target=work, daemon=True).start()

    def _on_app_checked(self, result, error: str) -> None:
        lines: list[str] = []
        if result is None:
            text, level = error, "error"
        elif result.is_outdated and not result.is_critical and not self._update_announce and result.newest.version == self.app_settings.skipped_app_version:
            text, level = f"Version {result.newest.version} is available (you skipped it)", "ok"  # Check Now still shows it.
        elif result.is_outdated:
            text, level = f"Update Available: {result.newest.version}", "critical" if result.is_critical else "update"
            # Every release, newest first, like the Changelog window: the new ones and the ones before, with the version
            # you have marked.
            lines = [
                f"## {r.name}{'  (the version you have)' if r.version == APP_VERSION else ''}\n\n{r.notes or 'No notes.'}"
                for r in result.releases
            ]
        else:
            text, level = "Up to date", "ok"
        self._finish_update_part("app", UpdatePart("GameTextReader", text, level, lines, result.newest.version if result and result.newest else "",
                                                   release=result.newest if result and result.is_outdated else None))

    def _on_addons_checked(self) -> None:
        if "addons" not in self._update_waiting:
            return  # The Check for Updates button on the Add-ons page.
        names = self.addons_page.names_with_updates()
        lines: list[str] = []
        if names:
            text, level = f"Update Available: {', '.join(names)}", "update"
            lines = self.addons_page.update_lines() or [f"- {name}" for name in names]
        elif self.addons_page.all_checks_worked():
            text, level = "Up to date", "ok"
        else:
            text, level = "Couldn't check. Check your internet connection.", "error"
        self._finish_update_part("addons", UpdatePart("Add-ons", text, level, lines, action="Go to Add-ons Tab" if names else ""))

    def _on_layouts_checked(self, found, error: str) -> None:
        lines: list[str] = []
        if found is None:
            text, level = error, "error"
        elif found:
            newer = [(entry, have) for _path, entry, have in found if entry.version > have]
            back = [(entry, have, layout_catalog_service.go_back(entry, have)) for _path, entry, have in found if entry.version < have]
            said = [f"Update Available: {', '.join(entry.name for entry, _have in newer)}"] if newer else []
            for critical, title in ((True, "Critical problem found"), (False, "Problem found")):
                names = [entry.name for entry, _have, record in back if record["critical"] == critical]
                if names:
                    said.append(f"{title}: {', '.join(names)}")
            text = ". ".join(said)
            level = "critical" if any(record["critical"] for _entry, _have, record in back) else "update"
            lines = [f"- {entry.name}: you have version {have}, version {entry.version} is shared" for entry, have in newer]
            lines += [f"- {entry.name}: the developer found a problem in version {have}. Replace it with version {entry.version}. Reason: {record['reason']}"
                      for entry, have, record in back]
            lines.append("Open the My Layouts tab: they are under Downloaded.")
        else:
            text, level = "Up to date", "ok"
        if found is not None:
            self._set_layout_updates({key: (have, entry) for key, entry, have in found})
        self._finish_update_part("layouts", UpdatePart("Layouts", text, level, lines))

    def _set_layout_updates(self, found: dict) -> None:
        """Which downloaded layouts have a newer version: the My Layouts tab marks them, and the Add-ons tab says so."""
        self._layout_updates = found
        self.my_layouts_tab.my_layouts.set_updates(found)
        self._tell_layout_updates()
        self._refresh_addons_alert()

    def _tell_layout_updates(self) -> None:
        """The note about downloaded layouts in the Add-ons tab, for what is waiting now."""
        found = list(self._layout_updates.values())
        self.addons_page.set_layout_updates(
            [entry.name for have, entry in found if entry.version > have], [entry.name for have, entry in found if entry.version < have])

    def _on_voices_checked(self, result, error: str) -> None:
        lines: list[str] = []
        if result is None:
            text, level = error, "error"
        else:
            self.voice_manager_page.forget_voice_catalog()
            new_voices = sum(found.new_voices for _, found in result)
            changed = sum(len(found.changed_keys) for _, found in result)
            parts = []
            if new_voices:
                parts.append(f"{new_voices} new voice{'s' if new_voices != 1 else ''}")
            if changed:
                parts.append(f"{changed} downloaded voice{'s' if changed != 1 else ''} with an update")
            if parts:
                text, level = f"Update Available: {', '.join(parts)}", "update"
                # Under each voice engine that has something: its new voices, and how many downloaded ones have an update.
                for engine, found in result:
                    if not (found.new_names or found.changed_keys):
                        continue
                    lines.append(f"### {engine}")
                    if found.new_names:
                        lines.append("New voices:\n\n" + "\n".join(f"- {name}" for name in found.new_names))
                    if found.changed_keys:
                        count = len(found.changed_keys)
                        columns = piper_service.columns_for_key if engine == "Piper" else kokoro_service.columns_for_key
                        names = []
                        for key in found.changed_keys:
                            name, country, kind = columns(key)
                            names.append(f"{name.capitalize()}, {country}, {kind.split(': ', 1)[-1]}")
                        lines.append(
                            f"{count} downloaded voice{'s' if count != 1 else ''} with an update:\n\n"
                            + "\n".join(f"- {name}" for name in names)
                        )
                lines.append("Open Voice Manager, then Download or Add Voices, to browse and download them.")
            else:
                text, level = "Up to date", "ok"
        self._voices_update_seen = False  # A new check: the dot may show again.
        self._refresh_voices_alert()
        self.voice_manager_page.refresh_update_note()
        action = "Download or Add Voices..." if result is not None and changed else ""
        self._finish_update_part("voices", UpdatePart("Voices", text, level, lines, action=action))

    def _finish_update_part(self, name: str, part: UpdatePart) -> None:
        self._update_found[name] = part
        self._update_waiting.discard(name)
        if self._update_waiting:
            return
        parts = [self._update_found[key] for key in ("app", "addons", "voices", "layouts") if key in self._update_found]
        self.settings_page.set_update_status("", [(part.title, part.text, part.level) for part in parts], announce=self._update_announce)
        found = [part for part in parts if part.level in ("update", "critical")]
        levels = {part.level for part in found if part.title != "Layouts"}  # The layouts have their own dot, on their tab.
        self._update_alert_level = "error" if "critical" in levels else "update" if levels else ""
        self._refresh_settings_alert()
        self._latest_found = found
        self.settings_page.set_latest_changes_available(bool(found))
        if found and not self._update_announce:
            self._show_latest_changes()  # Only after the check when the program starts.

    def _on_updates_seen(self) -> None:
        """Settings was opened and showed the waiting update: its tab's dot is done."""
        self._update_alert_level = ""
        self._refresh_settings_alert()

    def _on_voice_manager_seen(self) -> None:
        """The Voice Manager was opened: its tab's dot is done until a later check finds an update."""
        self._voices_update_seen = True
        self._refresh_voices_alert()

    def _refresh_voices_alert(self) -> None:
        """A yellow dot after the Voice Manager tab while a voice that is downloaded has a newer version."""
        waiting = bool(piper_service.voices_with_updates() or kokoro_service.voices_with_updates())
        shown = waiting and not self._voices_update_seen
        self._set_tab_alert("Voice Manager", "update" if shown else "", "", "A voice you downloaded has an update")

    def _show_latest_changes(self) -> None:
        """The window of what the last check found (it opens after the start-up check, and from Latest Changes in Settings).
        Once it has been seen, the dot on the Settings tab for it goes (it comes back with the next check that finds something)."""
        if not self._latest_found:
            return
        dialog = UpdatesFoundDialog(self._latest_found, self)
        dialog.exec()
        if dialog.install_app:
            app_part = next((part for part in self._latest_found if part.title == APP_TITLE), None)
            if app_part is not None:
                self._install_app_update(app_part.release)
            return
        if dialog.skip_version:
            self._skip_app_version()
            return
        if dialog.chosen == "Add-ons":
            self._show_tab("Add-ons")  # The person pressed the button for it.
        elif dialog.chosen == "Voices":
            # Update...: the Voice Manager's Download or Add Voices, showing the voices that are downloaded.
            self._show_tab("Voice Manager")
            self.voice_manager_page.show_installed_voices()

    def _skip_app_version(self) -> None:
        """Skip This Version: the start-up check leaves this version alone (a newer one is announced, and Check Now still shows it)."""
        app_part = next((part for part in self._latest_found if part.title == APP_TITLE), None)
        if app_part is None:
            return
        self.app_settings.skipped_app_version = app_part.latest
        app_settings_service.save_settings(self.app_settings)
        self._latest_found = [part for part in self._latest_found if part is not app_part]
        levels = {part.level for part in self._latest_found if part.title != "Layouts"}
        self._update_alert_level = "error" if "critical" in levels else "update" if levels else ""
        self._refresh_settings_alert()
        self.settings_page.set_latest_changes_available(bool(self._latest_found))
        self.settings_page.set_update_status("", [(APP_TITLE, f"Version {app_part.latest} is available (you skipped it)", "ok")])

    def _install_app_update(self, release) -> None:
        """Update Now: after asking, downloads the new version and checks it, then starts the helper that swaps the files and closes
        the program (the helper starts the new version). Nothing is changed when the download or the check fails."""
        size = f" ({layout_catalog_service.format_size(release.exe_size)})" if release.exe_size else ""
        box = QMessageBox(
            QMessageBox.Icon.Question, "Update", f"Download {APP_TITLE} {release.version}{size} and install it?\n\nThe program closes and starts "
            "again by itself. Your layouts and settings are kept.", QMessageBox.StandardButton.NoButton, self)
        go = box.addButton("Download and Install", QMessageBox.ButtonRole.AcceptRole)
        box.addButton("Cancel", QMessageBox.ButtonRole.RejectRole)
        box.setDefaultButton(go)
        box.exec()
        if box.clickedButton() is not go or not self._confirm_discard_changes("updating"):
            return
        dialog = AppUpdateDialog(release, self)
        if dialog.exec() != QDialog.DialogCode.Accepted or not dialog.path:
            return
        threading.Thread(target=download_counter.report_app_download, args=(release.version,), daemon=True).start()
        # The helper is started by closeEvent, once the window really closes: a close that is refused (a save prompt that is
        # cancelled, for example) then leaves nothing running that would swap the program later.
        self._update_file_to_install = dialog.path
        self.close()
        self._update_file_to_install = None  # Still open: the update was not started.

    def _apply_app_settings(self) -> None:
        self.settings_page.apply_settings(self.app_settings)
        self.read_areas_page.refresh_always_translate()
        self.addons_page.apply_engine_settings(self.app_settings)
        self._apply_engine_settings()
        self.hotkey_service.allow_mouse_left_right = self.app_settings.allow_mouse_left_right
        self._update_hotkeys_for_windows()
        self.scan_history_page.set_repeat_hotkey(self.app_settings.repeat_latest_hotkey)
        self.translation_page.apply_settings(self.app_settings)
        self.addons_page.refresh_translators()  # The translator in use may have changed: its panel holds the settings.
        self.voice_manager_page.apply_format(self.app_settings.voice_format, self.app_settings.voice_numbers)
        self.voice_manager_page.set_quick_listen_text(self.app_settings.quick_listen_text)
        self.help_page.apply_guide_voice(self.app_settings.guide_read_aloud, self.app_settings.guide_voice, self.app_settings.guide_speed)
        self._refresh_guide_voices()
        self._apply_sidebar_icons()
        self._apply_status_on_screen()
        self._update_translation_status()

    def _update_translation_status(self) -> None:
        """On the Read Areas page while translation is enabled: from and to which language (areas with Translate ticked)."""
        languages = translation_service.choose(True)  # Only when Enable Translation is on.
        self.read_areas_page.refresh_translation_column()
        self.read_areas_page.set_translation_status(
            f"Translation: {translation_service.language_name(languages[0])} -> {translation_service.language_name(languages[1])}"
            if languages
            else ""
        )

    def _apply_status_on_screen(self) -> None:
        self.read_areas_page.status_line.set_on_screen(self.app_settings.status_on_screen)

    def _refresh_settings_alert(self) -> None:
        """The dot after the Settings tab's name: for an update that is waiting, and for screens that have changed."""
        level, note = self._update_alert_level, "An update is waiting"
        if self._screens_alert:
            level = level or "update"
            note = note + ". Your screens have changed" if self._update_alert_level else "Your screens have changed"
        self._set_tab_alert("Settings", level, note)

    def _on_screens_changed(self, changed: bool) -> None:
        self._screens_alert = changed
        self._refresh_settings_alert()

    def _show_addons_alert(self, level: str) -> None:
        """A dot after the Add-ons tab's name while an add-on has an update (yellow) or is missing something (red,
        and it wins when there are both). A downloaded layout that has an update also makes it yellow."""
        self._addons_alert_level = level
        self._refresh_addons_alert()

    def _refresh_addons_alert(self) -> None:
        level, notes = self._addons_alert_level, []
        if level == "update":
            notes.append("An add-on has an update")
        if self._layout_updates:
            notes.append("A layout you downloaded has an update")
            level = level or "update"
        self._set_tab_alert("Add-ons", level, "An add-on is missing something", ". ".join(notes))

    def _blink_tab(self, tab: str) -> None:
        """Something was triggered in this tab: its blue dot shows at once, and stays for at least a moment (see
        _refresh_activity_dots, which keeps it while something in the tab is still running or speaking)."""
        self._blink_until[tab] = time.monotonic() + BLINK_MS / 1000
        self._refresh_activity_dots()

    def _refresh_activity_dots(self) -> None:
        """The blue dot after a tab's name: on while an area of the tab is reading or its voice is speaking (Read Areas), or a combo is
        running or a detection area is working on what it fired (Automations), and for a short moment after a trigger. It is only to
        look at (nothing is said)."""
        now = time.monotonic()
        busy = {
            "Read Areas": any(getattr(row, "active", False) for row in self.read_areas_page._rows),
            "Automations": any(bool(tile.property("active")) for tile in self.automations_page._tiles),
        }
        for tab, working in busy.items():
            show = working or now < self._blink_until.get(tab, 0.0)
            for tab_list in (self.main_tab_list, self.bottom_tab_list):
                for row in range(tab_list.count()):
                    item = tab_list.item(row)
                    if item.text() == tab and bool(item.data(BLINK_ROLE)) != show:
                        item.setData(BLINK_ROLE, show)
                        tab_list.viewport().update()

    def _set_tab_alert(self, tab: str, level: str, error_note: str, update_note: str = "") -> None:
        """A dot after a tab's name: yellow for "update", red for "error" (the screen reader says the note too)."""
        for tab_list in (self.main_tab_list, self.bottom_tab_list):
            for row in range(tab_list.count()):
                item = tab_list.item(row)
                if item.text() == tab:
                    item.setData(ALERT_ROLE, level)
                    description = TAB_DESCRIPTIONS.get(tab, "")
                    note = error_note if level == "error" else (update_note or error_note) if level else ""
                    item.setData(Qt.ItemDataRole.AccessibleDescriptionRole, f"{description}. {note}" if note else description)
            tab_list.viewport().update()

    def _apply_sidebar_icons(self) -> None:
        """Shows or hides the pictures on the sidebar's tabs, at the left or right (the screen reader keeps reading
        the name, then these words)."""
        side = self.app_settings.sidebar_icon_side if self.app_settings.sidebar_icons else ""
        for tab_list in (self.main_tab_list, self.bottom_tab_list):
            tab_list.itemDelegate().icon_side = side
            for row in range(tab_list.count()):
                item = tab_list.item(row)
                item.setData(ICON_ROLE, TAB_ICONS.get(item.text(), ""))
                if not item.data(ALERT_ROLE):
                    item.setData(Qt.ItemDataRole.AccessibleDescriptionRole, TAB_DESCRIPTIONS.get(item.text(), ""))
            tab_list.viewport().update()

    def _apply_engine_settings(self) -> None:
        """Tells the voice engines how to turn text into speech."""
        for engine in ("piper", "kokoro"):
            self.tts_service.configure_speaking(
                engine,
                getattr(self.app_settings, f"{engine}_start_mode"),
                getattr(self.app_settings, f"{engine}_split_mode"),
            )

    def _on_engine_settings_changed(self) -> None:
        self._save_app_settings()
        self._apply_engine_settings()

    def _remember_layout_path(self, path: str) -> None:
        """The layout that was last loaded or saved ("" for none), opened again on the next start."""
        if path != self.app_settings.last_layout_path:
            self.app_settings.last_layout_path = path
            self._save_app_settings()

    def _save_app_settings(self) -> None:
        self.settings_page.fill_settings(self.app_settings)
        self.addons_page.fill_engine_settings(self.app_settings)
        self.translation_page.fill_settings(self.app_settings)
        self.app_settings.voice_format = self.voice_manager_page.voice_format()
        self.app_settings.voice_numbers = self.voice_manager_page.voice_numbers()
        self.app_settings.quick_listen_text = self.voice_manager_page.quick_listen_text()
        read_aloud, guide_voice, guide_speed = self.help_page.guide_voice()
        self.app_settings.guide_read_aloud, self.app_settings.guide_speed = read_aloud, guide_speed
        self.app_settings.guide_voice = guide_voice or self.app_settings.guide_voice
        self._apply_sidebar_icons()
        self._apply_status_on_screen()
        self.app_settings.repeat_latest_hotkey = self.scan_history_page.repeat_hotkey
        self.hotkey_service.allow_mouse_left_right = self.app_settings.allow_mouse_left_right
        self._update_hotkeys_for_windows()
        try:
            app_settings_service.save_settings(self.app_settings)
        except OSError as error:
            logging.error("Couldn't save the settings: %s", error)

    def _build_file_menu(self) -> None:
        """The standard File menu at the top left: loading and saving
        layouts. Its shortcuts work from anywhere in the window."""
        self._install_navigation_shortcuts()
        file_menu = self.menuBar().addMenu("&File")

        new_action = file_menu.addAction("&New Layout")
        new_action.setShortcut(QKeySequence.StandardKey.New)
        new_action.triggered.connect(self._on_new_layout)

        load_action = file_menu.addAction("&Open Layout")
        load_action.setShortcut(QKeySequence.StandardKey.Open)
        load_action.triggered.connect(self._on_load_layout)

        self._save_action = file_menu.addAction("&Save")
        self._save_action.setShortcut(QKeySequence.StandardKey.Save)
        # Always there, also when nothing changed: Ctrl+S saves whenever it is pressed. What has not been saved is shown by the * in the
        # window's title (see _update_save_button).
        self._save_action.triggered.connect(self._on_save_layout)

        save_as_action = file_menu.addAction("Save &As...")
        save_as_action.setShortcut(QKeySequence("Ctrl+Shift+S"))
        save_as_action.triggered.connect(self._on_save_layout_as)

        file_menu.addSeparator()
        debug_action = file_menu.addAction("&Debug Console")
        debug_action.triggered.connect(self._open_debug_window)

    def _system_report(self) -> str:
        """The report on this computer and the app (see services/system/system_report.py); the
        screens are only known here."""
        from PySide6.QtGui import QGuiApplication

        primary = QGuiApplication.primaryScreen()
        screens = [
            f"Screen {number}: {screen.size().width()} by {screen.size().height()}, "
            f"scaling {round(screen.devicePixelRatio() * 100)}%{' (main)' if screen is primary else ''}"
            for number, screen in enumerate(QGuiApplication.screens(), start=1)
        ]
        extra = [
            f"OCR engine in use: {self.settings_page.ocr_engine}, language: {self.settings_page.ocr_language() or 'default'}",
            f"Layout: {self.current_layout_path or 'none saved or loaded yet'}",
        ]
        try:
            voices = len(self.tts_service.system_voices())
        except RuntimeError:
            voices = 0  # No Windows voices on this system.
        return system_report.build(screens, voices, extra)

    def _log_system_report(self) -> None:
        """At startup, so every log begins with what it was written on."""
        logging.info(self._system_report())

    def _open_debug_window(self) -> None:
        # One Debug Console at a time: opening it again brings it forward.
        if self._debug_window is None:
            self._debug_window = DebugWindow()
        self._debug_window.show()
        self._debug_window.raise_()
        self._debug_window.activateWindow()

    def _build_sidebar(self) -> QWidget:
        sidebar = QWidget(self)
        sidebar.setFixedWidth(TAB_COLUMN_WIDTH)
        sidebar.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        sidebar.setStyleSheet(f"background-color: {SIDEBAR_BACKGROUND};")

        layout = QVBoxLayout(sidebar)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        self.main_tab_list = self._build_tab_list(MAIN_TAB_NAMES)
        self.main_tab_list.currentRowChanged.connect(self._on_main_row_changed)
        self.main_tab_list.installEventFilter(self)
        layout.addWidget(self.main_tab_list)

        layout.addStretch()

        self.bottom_tab_list = self._build_tab_list(BOTTOM_TAB_NAMES)
        self.bottom_tab_list.currentRowChanged.connect(self._on_bottom_row_changed)
        self.bottom_tab_list.installEventFilter(self)
        layout.addWidget(self.bottom_tab_list)

        # Both lists always keep a real selected row (never -1): a QListWidget
        # with no selection auto-selects row 0 the instant it receives keyboard
        # focus, which was silently flipping the visible page just from tabbing
        # past it, and is also what Qt's accessibility bridge was logging
        # "Selection index 0 out of range" about. Which list is "active" (and
        # therefore which one's row drives the page shown) is tracked separately
        # via the activeGroup property below, driven by focus.
        self.main_tab_list.blockSignals(True)
        self.bottom_tab_list.blockSignals(True)
        start = MAIN_TAB_NAMES.index("My Layouts")  # The program starts on My Layouts, with the layout that was open last time loaded.
        self.main_tab_list.setCurrentRow(start)
        self.bottom_tab_list.setCurrentRow(0)
        self.main_tab_list.blockSignals(False)
        self.bottom_tab_list.blockSignals(False)

        self._set_active_list(self.main_tab_list)
        self.page_stack.setCurrentIndex(start)

        return sidebar

    def _set_active_list(self, active_list: QListWidget) -> None:
        self._active_list = active_list
        for tab_list in (self.main_tab_list, self.bottom_tab_list):
            tab_list.setProperty("activeGroup", tab_list is active_list)
            tab_list.style().unpolish(tab_list)
            tab_list.style().polish(tab_list)
            # The open tab's name in bold. Set per item: a stylesheet
            # font-weight on ::item isn't reliably applied to list items.
            for row in range(tab_list.count()):
                item = tab_list.item(row)
                font = item.font()
                font.setBold(tab_list is active_list and row == tab_list.currentRow())
                item.setFont(font)

    def _show_page_for(self, source_list: QListWidget, row: int) -> None:
        if row < 0:
            return
        if source_list is self.main_tab_list:
            self.page_stack.setCurrentIndex(row)
        else:
            self.page_stack.setCurrentIndex(len(MAIN_TAB_NAMES) + row)

    def _remember_focus(self, _old, new) -> None:
        self._previous_focus = new

    def _focus_fell_to_sidebar(self) -> bool:
        """Whether the focus has just come to a sidebar list because the control in a page that had
        it is no longer there to take it (hidden, or switched off). Qt hands the focus on along its
        Tab order then, and the last control of a page is followed by the sidebar."""
        previous = self._previous_focus
        if previous is None or not shiboken6.isValid(previous) or not self.page_stack.isAncestorOf(previous):
            return False
        return not (previous.isVisible() and previous.isEnabled())

    def _return_focus_to_page(self) -> None:
        """Gives the focus to the next control of the page that can take it, so it isn't left on the sidebar."""
        previous = self._previous_focus
        candidate = previous.nextInFocusChain() if previous is not None and shiboken6.isValid(previous) else None
        for _ in range(500):
            if candidate is None or candidate is previous:
                break
            if (
                self.page_stack.isAncestorOf(candidate)
                and candidate.isVisible()
                and candidate.isEnabled()
                and candidate.focusPolicy() & Qt.FocusPolicy.TabFocus
            ):
                candidate.setFocus(Qt.FocusReason.OtherFocusReason)
                return
            candidate = candidate.nextInFocusChain()
        entry = self._content_entry_widget()
        if entry is not None:
            entry.setFocus(Qt.FocusReason.OtherFocusReason)

    # -- moving around with the keyboard ---------------------------------------------------------------

    def _install_navigation_shortcuts(self) -> None:
        """F6 and Shift+F6 move between the big areas of the window (the tabs on the left, the page, a panel that has slid in);
        Ctrl+Tab and Ctrl+Shift+Tab (or Ctrl+Page Down and Ctrl+Page Up) show the next and the previous tab. They work from anywhere in
        the window, and are listed on the My Layouts tab, behind the No Mouse? Use These Keys button."""
        for keys, action in (
            ("F6", lambda: self._move_between_areas(1)), ("Shift+F6", lambda: self._move_between_areas(-1)),
            ("Ctrl+Tab", lambda: self._step_tab(1)), ("Ctrl+Shift+Tab", lambda: self._step_tab(-1)),
            ("Ctrl+PgDown", lambda: self._step_tab(1)), ("Ctrl+PgUp", lambda: self._step_tab(-1)),
        ):
            QShortcut(QKeySequence(keys), self, activated=action, context=Qt.ShortcutContext.WindowShortcut)

    def _step_tab(self, step: int) -> None:
        """Ctrl+Tab: the next tab (or the previous), round the whole list of tabs. The person pressed the keys, so it is their move."""
        current = self.page_stack.currentIndex()
        self._show_tab(TAB_NAMES[(current + step) % len(TAB_NAMES)])

    def _side_panel_entry(self) -> QWidget | None:
        """The first control of a panel that has slid in on the page shown, or None when there is none."""
        from ui.widgets.slide_panel import SlidePanel

        for panel in self.page_stack.currentWidget().findChildren(SlidePanel):
            if not panel.isVisible() or panel.height() < 20 or panel.width() < 20:
                continue
            controls = [w for w in panel.findChildren(QWidget)
                        if w.isVisible() and w.isEnabled() and bool(w.focusPolicy() & Qt.FocusPolicy.TabFocus) and w.width() > 2 and w.height() > 2]
            if controls:
                return min(controls, key=lambda w: (w.mapTo(self, w.rect().topLeft()).y(), w.mapTo(self, w.rect().topLeft()).x()))
        return None

    def _move_between_areas(self, step: int) -> None:
        """F6: the focus goes to the next area: the tabs on the left, the page, a panel that has slid in. Shift+F6 goes back."""
        sidebar = getattr(self, "_active_list", None) or self.main_tab_list
        areas = [("the tabs", sidebar), ("the page", self._content_entry_widget())]
        panel = self._side_panel_entry()
        if panel is not None:
            areas.append(("the panel", panel))
        areas = [(name, target) for name, target in areas if target is not None]
        focus = QApplication.focusWidget()
        here = 1  # The page, unless the focus is in the tabs or in the panel.
        if focus is not None:
            if focus in (self.main_tab_list, self.bottom_tab_list):
                here = 0
            elif panel is not None and self._in_side_panel(focus):
                here = len(areas) - 1
        target = areas[(min(here, len(areas) - 1) + step) % len(areas)][1]
        target.setFocus(Qt.FocusReason.TabFocusReason)

    def _in_side_panel(self, widget: QWidget) -> bool:
        from ui.widgets.slide_panel import SlidePanel

        parent = widget
        while parent is not None:
            if isinstance(parent, SlidePanel):
                return True
            parent = parent.parentWidget()
        return False

    def _content_entry_widget(self) -> QWidget | None:
        return getattr(self.page_stack.currentWidget(), "first_focus_widget", None)

    def _update_hotkeys_for_windows(self) -> None:
        window_open = any(
            isinstance(widget, QDialog) and widget.isVisible()
            and (widget.isActiveWindow() or not widget.property("hotkeys_pause_only_in_front"))
            for widget in QApplication.topLevelWidgets()
        )
        self.hotkey_service.paused_for_window = self.app_settings.disable_hotkeys_in_windows and window_open

    def _leave_text_box_on_outside_click(self, clicked) -> None:
        """Clicking on the page's background, or on a label, while typing in a text box or number box ends the
        typing (the box is committed), like clicking another control does. The focus goes to the page, not
        nowhere, so it can't fall to the sidebar."""
        focus = QApplication.focusWidget()
        if not isinstance(focus, (QLineEdit, QSpinBox, QDoubleSpinBox, QPlainTextEdit, QTextEdit)):
            return
        if not isinstance(clicked, QWidget) or clicked.window() is not self or clicked.focusPolicy() != Qt.FocusPolicy.NoFocus:
            return
        # A click inside the box itself (its viewport, or the number box it sits in) is not outside.
        widget = clicked
        while widget is not None:
            if widget is focus or widget is focus.parentWidget():
                return
            widget = widget.parentWidget()
        page = self.page_stack.currentWidget()
        if page is not None and page.focusPolicy() == Qt.FocusPolicy.NoFocus:
            page.setFocusPolicy(Qt.FocusPolicy.ClickFocus)
        if page is not None:
            page.setFocus(Qt.FocusReason.MouseFocusReason)

    def eventFilter(self, watched, event) -> bool:
        # This sees every event in the app, so it looks at the type once, and lets the
        # ones it has no use for go by.
        kind = event.type()
        if kind not in _WATCHED_EVENT_TYPES:
            return False
        if kind in (QEvent.Type.DragEnter, QEvent.Type.DragMove, QEvent.Type.Drop):
            # Checked app-wide, so a layout file dropped over a text box
            # loads instead of the box taking its file name as text.
            paths = _dropped_layout_paths(event.mimeData())
            if paths and isinstance(watched, QWidget) and watched.window() is self:
                event.acceptProposedAction()
                if kind == QEvent.Type.Drop:
                    # After the drop has finished, so the unsaved-changes
                    # question doesn't open in the middle of it.
                    QTimer.singleShot(0, lambda: self._load_dropped_layouts(paths))
                return True
        if kind == QEvent.Type.MouseButtonPress:
            self._leave_text_box_on_outside_click(watched)
            return False
        if kind in (QEvent.Type.Show, QEvent.Type.Hide, QEvent.Type.WindowActivate, QEvent.Type.WindowDeactivate) and isinstance(watched, QDialog):
            # Checked once the show/hide has fully happened.
            QTimer.singleShot(0, self._update_hotkeys_for_windows)
        if kind == QEvent.Type.FocusIn and watched in (self.main_tab_list, self.bottom_tab_list):
            if self._focus_fell_to_sidebar():
                # A control that had the focus was hidden or switched off, and the focus landed
                # here by itself: that is not the user choosing a tab, so the page stays.
                QTimer.singleShot(0, self._return_focus_to_page)
                return False
            self._set_active_list(watched)
            self._show_page_for(watched, watched.currentRow())
        elif kind == QEvent.Type.KeyPress and watched in (self.main_tab_list, self.bottom_tab_list):
            key = event.key()
            # With Num Lock off a numpad key arrives as a movement key (Numpad 1 as End, which would jump the sidebar to its last tab).
            # When that key is one of the program's hotkeys it is only a hotkey, so the list does not move.
            if event.modifiers() & Qt.KeyboardModifier.KeypadModifier and NUMPAD_MOVES.get(key) and self.hotkey_service.uses_key(NUMPAD_MOVES[key]):
                return True
            no_modifiers = event.modifiers() == Qt.KeyboardModifier.NoModifier
            # Whichever sidebar list you're on, Tab (or Right, matching the sidebar
            # being visually to the left of the content) should drop you straight
            # into that tab's content instead of first detouring through the other
            # sidebar group (the two lists exist for visual grouping only, they're
            # meant to read as one continuous tab strip).
            if key in (Qt.Key.Key_Tab, Qt.Key.Key_Right) and no_modifiers:
                entry_widget = self._content_entry_widget()
                if entry_widget is not None:
                    entry_widget.setFocus(Qt.FocusReason.TabFocusReason)
                    return True
            elif key == Qt.Key.Key_Down and watched is self.main_tab_list and watched.currentRow() == watched.count() - 1:
                self.bottom_tab_list.setCurrentRow(0)
                self.bottom_tab_list.setFocus(Qt.FocusReason.TabFocusReason)
                return True
            elif key == Qt.Key.Key_Up and watched is self.bottom_tab_list and watched.currentRow() == 0:
                self.main_tab_list.setCurrentRow(self.main_tab_list.count() - 1)
                self.main_tab_list.setFocus(Qt.FocusReason.TabFocusReason)
                return True
        elif (
            kind == QEvent.Type.KeyPress
            and event.key() in (Qt.Key.Key_Backtab, Qt.Key.Key_Left)
            and watched is self._content_entry_widget()
            # In a text box, Left moves the cursor instead.
            and not (event.key() == Qt.Key.Key_Left and isinstance(watched, (QLineEdit, QPlainTextEdit, QTextEdit)))
        ):
            # Mirrors the Tab/Right shortcut above: Shift+Tab (or Left, leaving
            # back towards the sidebar) out of a page's first control returns to
            # whichever sidebar list opened it, instead of falling back to
            # wherever that widget's own original (pre-redirect) chain
            # predecessor happened to be.
            self._active_list.setFocus(Qt.FocusReason.BacktabFocusReason)
            return True
        return super().eventFilter(watched, event)

    def _flash_layout_tabs(self) -> None:
        """Shows that a layout was opened: the tabs it fills light up together, stay a moment, and fade again."""
        if self._layout_flash is None:
            self._layout_flash = QVariantAnimation(self)
            self._layout_flash.setDuration(FLASH_MS)
            for at, light in ((0.0, 0), (0.1, 255), (0.7, 255), (1.0, 0)):
                self._layout_flash.setKeyValueAt(at, light)
            self._layout_flash.valueChanged.connect(self._set_layout_light)
        self._layout_flash.stop()
        self._layout_flash.start()

    def _set_layout_light(self, light) -> None:
        for name in LAYOUT_TAB_NAMES:
            self.main_tab_list.item(MAIN_TAB_NAMES.index(name)).setData(FLASH_ROLE, int(light))

    def _build_tab_list(self, names: list[str]) -> QListWidget:
        tab_list = QListWidget(self)
        tab_list.setFixedWidth(TAB_COLUMN_WIDTH)
        tab_list.setFixedHeight(len(names) * TAB_ROW_HEIGHT + 1)
        tab_list.setAccessibleName("Section tabs")
        tab_list.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        tab_list.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        tab_list.setFrameShape(QFrame.Shape.NoFrame)
        tab_list.setStyleSheet(
            "QListWidget { background-color: white; border: none; border-top: 1px solid #e0e0e0; outline: none; }"
            "QListWidget::item { border-bottom: 1px solid #e0e0e0; }"
            "QListWidget::item:selected { background-color: white; color: black; }"
            "QListWidget[activeGroup=\"true\"]::item:selected { background-color: #cce4f7; color: black; }"
        )

        for name in names:
            tab_list.addItem(name)
        tab_list.setItemDelegate(_TabDelegate(tab_list))
        tab_list.setUniformItemSizes(True)

        for i in range(tab_list.count()):
            tab_list.item(i).setSizeHint(QSize(TAB_COLUMN_WIDTH, TAB_ROW_HEIGHT))

        return tab_list

    def _build_page_stack(self) -> QStackedWidget:
        stack = QStackedWidget(self)

        # Built up front, out of TAB_NAMES order: ReadAreasPage needs a live
        # reference to it (to read whichever OCR engine is currently
        # selected at read time, not just whatever was selected when the
        # row was created).
        self.settings_page = SettingsPage(self.tts_service, self.hotkey_service, stack)

        for position, name in enumerate(TAB_NAMES):
            self._report_progress(40 + 40 * position // len(TAB_NAMES), f"Building {name}")
            if name == "Read Areas":
                page = ReadAreasPage(
                    self.hotkey_service,
                    self.tts_service,
                    self.settings_page,
                    stack,
                    self.text_replacements,
                    self.text_filters,
                )
                self.read_areas_page = page
            elif name == "Scan History":
                page = ScanHistoryPage(self.scan_history, self.tts_service, self.hotkey_service, stack)
                self.scan_history_page = page
            elif name == "Text Rules":
                # Text Filters on top and Text Replacement under them.
                self.text_filters_page = TextFiltersPage(self.text_filters)
                self.text_replacement_page = TextReplacementPage(self.text_replacements, self.tts_service)
                page = TextRulesPage(self.text_filters_page, self.text_replacement_page, stack)
            elif name == "Automations":
                page = AutomationsPage(
                    self.automations,
                    self.hotkey_service,
                    area_names=self.read_areas_page.area_names,
                    read_area=self._read_area_for_automation,
                    capture_area=self._capture_area_for_automation,
                    read_picture=self._read_picture_for_automation,
                    is_speaking=self._is_speaking,
                    capture=lambda region: capture_region(region, fullscreen_mode=self.settings_page.fullscreen_mode),
                    has_text=self._has_text,
                    parent=stack,
                )
                self.automations_page = page
            elif name == "Voice Manager":
                page = VoiceManagerPage(self.tts_service, stack)
                self.voice_manager_page = page
            elif name in ("My Layouts", "Layout Browser"):
                page = LayoutTabPage(
                    "mine" if name == "My Layouts" else "browser", stack, lambda: self.current_layout_path, self._layout_folder,
                    self.tts_service, self.hotkey_service, lambda: self.app_settings.quick_listen_text,
                    lambda: self.app_settings.last_layout_path,
                )
                page.layout_chosen.connect(self._on_tab_layout_chosen)
                page.layout_renamed.connect(self._on_layout_renamed)
                page.merge_ready.connect(self._on_merge_ready)
                page.my_layouts_requested.connect(lambda: self._show_tab("My Layouts"))
                if name == "My Layouts":
                    self.my_layouts_tab = page
                    page.my_layouts.new_requested.connect(self._on_new_layout_in_my_layouts)
                else:
                    self.layout_browser_tab = page
            elif name == "Add-ons":
                page = AddonsPage(stack, self.settings_page.ocr)
                self.addons_page = page
                # The translation settings are shown inside the panel of the translator in use.
                self.translation_page = TranslationPage(page)
                page.set_translation_page(self.translation_page)
            elif name == "Settings":
                page = self.settings_page
            elif name == "Help & Info":
                page = HelpInfoPage(stack)
                self.help_page = page
                page.system_report = self._system_report
                page.how_to_use_requested.connect(self._open_how_to_use)
                page.open_tab_requested.connect(self._show_tab)
                page.guide_requested.connect(self.start_guide)
                page.guide_voice_changed.connect(self._save_app_settings)
            else:
                page = QWidget(stack)
                page_layout = QVBoxLayout(page)
                page_layout.addWidget(QLabel(name, page))
            stack.addWidget(page)

        self.page_stack = stack
        self.read_areas_page.place_layout_status(self.layout_status)
        self.read_areas_page.scan_finished.connect(self.scan_history.add)
        self.read_areas_page.scan_finished.connect(lambda *_args: self._blink_tab("Read Areas"))
        self.automations_page.triggered.connect(lambda: self._blink_tab("Automations"))
        self.read_areas_page.area_renamed.connect(self.automations.rename_target)
        self.read_areas_page.areas_changed.connect(self.automations_page.refresh_targets)
        self.automations_page.detections.notice.connect(self.settings_page.show_status_notice)
        self._program_answer_path: str | None = None  # Set while the answer about a layout's program is still to be saved.
        self.automations_page.detections.auto_choice_changed.connect(self._save_program_answer)
        self.settings_page.place_detection_settings(self.automations_page.detections.pick_settings)
        self.voice_manager_page.format_changed.connect(self._save_app_settings)
        self.voice_manager_page.quick_listen_changed.connect(self._save_app_settings)
        self.voice_manager_page.voices_changed.connect(self.read_areas_page.refresh_voices)
        self.voice_manager_page.voices_changed.connect(self._refresh_voices_alert)
        self.voice_manager_page.shown.connect(self._on_voice_manager_seen)
        self.voice_manager_page.voices_changed.connect(self.scan_history_page.refresh_voices)
        self.voice_manager_page.voices_changed.connect(self._refresh_guide_voices)
        self.voice_manager_page.open_add_ons_requested.connect(self._show_add_ons)
        self.addons_page.addons_changed.connect(self.voice_manager_page.notify_voices_changed)
        self.addons_page.addons_changed.connect(self._on_addons_changed)
        self.addons_page.addons_changed.connect(self.addons_page.refresh_translators)
        self.addons_page.translator_chosen.connect(self.translation_page.refresh_translator)
        self.addons_page.translator_chosen.connect(self._save_app_settings)
        self.addons_page.translator_chosen.connect(self._update_translation_status)
        self.read_areas_page.open_translation_requested.connect(self._show_translator_panel)
        # The Add-ons tiles say which read areas read with an engine of their own.
        self.settings_page.ocr.areas_using = self.read_areas_page.area_names_using_ocr
        self.read_areas_page.areas_changed.connect(self.settings_page.ocr.notify_view)
        self.translation_page.changed.connect(self._save_app_settings)
        self.translation_page.changed.connect(self._update_translation_status)
        self.addons_page.addons_changed.connect(self.settings_page.refresh_ocr_engines)
        # Picking the language to translate from is checked against the OCR language (and fixed when asked to).
        self._ocr_language_guard = OcrLanguageGuard(
            self.settings_page.ocr, lambda: self.translation_page.ocr_follows_translation, lambda: self
        )
        self.translation_page.source_check = self._ocr_language_guard.check
        self.read_areas_page.source_check = self._ocr_language_guard.check
        self.settings_page.language_check = self._ocr_language_guard.check_when_reading
        return stack

    # -- reading, for automations and the Stop Reading hotkey ----------------

    def _read_area_for_automation(self, name: str, on_done) -> bool:
        row = self.read_areas_page.row_by_name(name)
        if row is None:
            return False
        row.read_for_automation(on_done)
        return True

    def _capture_area_for_automation(self, name: str):
        row = self.read_areas_page.row_by_name(name)
        return row.capture_for_automation() if row is not None else None

    def _read_picture_for_automation(self, name: str, picture, on_done) -> bool:
        row = self.read_areas_page.row_by_name(name)
        if row is None:
            return False
        row.read_for_automation(on_done, picture)
        return True

    def _has_text(self, image) -> bool:
        page = self.settings_page
        if page.ocr_engine is None:
            return False
        engine, language = page.ocr_engine, page.ocr_language()
        if ocr_service.is_online(engine):
            # This check runs again and again for Detection Areas: sending each picture to an online engine
            # would use up its free amount (or credit) in minutes, so it is done on this computer instead.
            local = [candidate for candidate in ocr_service.available_engines() if not ocr_service.is_online(candidate)]
            if not local:
                return False
            engine, language = local[0], None
        text = recognize_text(image, engine, language, page.ocr_min_confidence())
        return bool(text.strip())

    def _is_speaking(self) -> bool:
        try:
            return self.tts_service.is_speaking()
        except RuntimeError:
            return False  # No speech engine on this platform.

    def _stop_reading(self) -> None:
        # Running combos stop too, or their next step would start talking
        # right after.
        self.automations_page.stop_all()
        read_service.stop_reading(self.tts_service)

    def _hotkey_entries(self) -> list[HotkeyEntry]:
        """Every hotkey of the app, for the All Hotkeys panel in Settings: where each one is set stays where it is, this
        only hands over what is there and how to change it."""
        settings = self.settings_page
        entries: list[HotkeyEntry] = []
        for name, action in (
            ("Stop Reading", settings.stop_hotkey),
            ("Pause / Resume", settings.pause_hotkey),
            ("Master Hotkey", settings.master_hotkey),
            ("Area Editor", settings.edit_area_hotkey),
        ):
            if action is not None:
                entries.append(HotkeyEntry(
                    "Settings", lambda name=name: name, lambda action=action: action.hotkey, action.capture,
                    lambda hotkey, action=action: (action.set_hotkey(hotkey), action.changed.emit()),
                    action.button.accessibleDescription,
                ))
        picker = self.automations_page.detections.pick_hotkey
        entries.append(HotkeyEntry(
            "Settings", lambda: "Create a Detection Area", lambda: picker.hotkey, picker.capture,
            lambda hotkey: (picker.set_hotkey(hotkey), picker.changed.emit()),
            picker.button.accessibleDescription, in_layout=True,
        ))
        history = self.scan_history_page
        entries.append(HotkeyEntry(
            "Scan History", lambda: REPEAT_HOTKEY_NAME, lambda: history.repeat_hotkey, history.hotkey_capture,
            history._on_new_repeat_hotkey,
            history._hotkey_button.accessibleDescription,
        ))
        for row in self.read_areas_page._rows:
            entries.append(
                HotkeyEntry("Read Areas", row.name_edit.text, lambda row=row: row.hotkey, row.hotkey_capture, row.set_hotkey_value,
                    lambda row=row: self._area_hotkey_description(row), in_layout=True,
                )
            )
        for card in self.automations_page._combo_widgets:
            entries.append(
                HotkeyEntry(
                    "Combos", lambda card=card: card.combo.name, lambda card=card: card.hotkey.hotkey, card.hotkey.capture,
                    lambda hotkey, card=card: (card.hotkey.set_hotkey(hotkey), card.hotkey.changed.emit()),
                    card.hotkey.button.accessibleDescription, in_layout=True,
                )
            )
        return entries

    @staticmethod
    def _area_hotkey_description(row) -> str:
        """What an area's hotkey does, by the kind of area."""
        if row.read_clipboard:
            return "Reads what you just copied."
        if row.ocr_engine == selected_text_service.SELECTED_TEXT:
            return "Reads the text you selected."
        if isinstance(row, AutoReadAreaRow):
            return "Opens the picker to drag out a spot on the screen, then reads it."
        return "Reads this area's box on the screen."

    def first_start_pending(self) -> bool:
        """Whether this is the very first start: the welcome window comes first, alone (see main.py)."""
        return not self.app_settings.first_start_done

    def _show_after_welcome(self) -> None:
        """The main window comes up once the welcome window no longer needs the screen to itself."""
        if not self.isVisible():
            self.show()
            QApplication.setQuitOnLastWindowClosed(True)

    def _startup_dialogs(self) -> None:
        """The first time the program starts: the welcome window, then the question about the OCR engine (one after the other)."""
        if self.app_settings.first_start_done:
            self._ask_first_ocr_engine()
            return
        self._first_start_open = True
        # Not modal: its buttons can show Settings or Help & Info behind it, and those can be looked at while it stays open.
        # Alone on the first start (the main window is not shown yet): then it has no owner, so it has its own taskbar button.
        dialog = FirstStartDialog([(name, TAB_ICONS.get(name, "")) for name in MAIN_TAB_NAMES[:3]], self if self.isVisible() else None)
        self._first_start_dialog = dialog
        applied: list = [None]  # What has been put into Settings so far, so a later change there is not undone.

        def apply() -> None:
            self._apply_first_start_answers(dialog.answers, applied[0])
            applied[0] = dataclasses.replace(dialog.answers)

        def show_tab(tab: str) -> None:
            apply()  # So Settings shows what was picked.
            self._show_after_welcome()  # The tab is looked at behind the welcome window, so the main window is needed now.
            self._show_tab(tab)  # The person pressed the button for it.
            dialog.raise_()
            dialog.activateWindow()

        def finished(_result: int) -> None:
            apply()
            self._show_after_welcome()
            self._first_start_open = False
            self._first_start_dialog = None
            self.app_settings.first_start_done = True
            app_settings_service.save_settings(self.app_settings)
            self._ask_first_ocr_engine()
            if dialog.finished_by_button:
                self._ask_for_guided_tour()

        dialog.open_requested.connect(show_tab)
        dialog.finished.connect(finished)
        dialog.show()

    def _ask_for_guided_tour(self) -> None:
        """After Finish in the welcome window: asks whether to be shown around, one step at a time (the first of the Step-by-Step Guides)."""
        dialog = GuidedTourDialog(self)
        dialog.exec()
        if dialog.take_tour:
            self.start_guide(1)

    def _apply_first_start_answers(self, answers, before=None) -> None:
        """What was picked in the first-start window goes where it is set in Settings (so it shows there, and is saved). `before` is
        what was applied earlier: only what has changed since is applied again."""
        page = self.settings_page

        def changed(name: str) -> bool:
            return before is None or getattr(before, name) != getattr(answers, name)

        for name, box in (
            ("check_app", page.app_update_checkbox),
            ("check_addons", page.auto_check_addon_updates_checkbox), ("check_voices", page.auto_check_voice_updates_checkbox),
            ("check_layouts", page.auto_check_layout_updates_checkbox),
        ):
            if changed(name):
                box.setChecked(getattr(answers, name))
        if changed("icons"):
            page.sidebar_icons_checkbox.setChecked(answers.icons != "off")
            if answers.icons != "off":
                page._sidebar_side_combo.setCurrentIndex(max(page._sidebar_side_combo.findData(answers.icons), 0))
        checks = ("check_app", "check_addons", "check_voices", "check_layouts")
        if any(getattr(answers, name) for name in checks) and any(changed(name) for name in checks):
            QTimer.singleShot(1500, self._startup_update_checks)  # Looks now, as it will at every start.

    def _support_reminder_tick(self, tries: int = 0) -> None:
        """At start: the rare support window, when it is due. If another window is open (or something is being read), it waits a
        moment and looks again, up to 15 times; after that it is left until the next start."""
        busy = (self._first_start_open or QApplication.activeModalWidget() is not None or self._is_speaking()
                or bool(self.automations_page.detections._watched) or not self.isActiveWindow())
        settings = self.app_settings
        if not support_reminder_service.due(settings.support_reminder and settings.first_start_done, settings.launch_count,
                                            settings.support_reminder_last, date.today(), busy):
            if busy and tries < 15 and support_reminder_service.due(
                    settings.support_reminder and settings.first_start_done, settings.launch_count,
                    settings.support_reminder_last, date.today(), False):
                QTimer.singleShot(2000, lambda: self._support_reminder_tick(tries + 1))  # It is due, only not now.
            return
        settings.support_reminder_last = date.today().isoformat()
        dialog = SupportReminderDialog(self)
        dialog.exec()
        if dialog.stop_showing:
            self.settings_page.support_reminder_checkbox.setChecked(False)
        app_settings_service.save_settings(settings)
        if dialog.show_feedback:
            self._show_tab("Help & Info")
            QTimer.singleShot(SCROLL_DELAY_MS, self.help_page.show_report_button)

    def _ask_first_ocr_engine(self) -> None:
        """After the first start, when Tesseract is installed too: Windows OCR or Tesseract. Cancel means Windows OCR, and it is
        not asked again."""
        engines = ocr_service.available_engines()
        if not self._ocr_not_chosen or ocr_service.WINDOWS_OCR not in engines or ocr_service.TESSERACT_OCR not in engines:
            return
        self._ocr_not_chosen = False
        dialog = FirstOcrChoiceDialog(self)
        tesseract = dialog.exec() == QDialog.DialogCode.Accepted and dialog.tesseract
        self.settings_page.ocr.choose_engine(ocr_service.TESSERACT_OCR if tesseract else ocr_service.WINDOWS_OCR)

    def _show_usage_reminder(self) -> None:
        """Once each time the app starts: the online services that are enabled, each with a button to its usage page."""
        if not self.settings_page.usage_reminder:
            return  # Turned off in Settings.
        if self._first_start_open:
            QTimer.singleShot(2000, self._show_usage_reminder)  # After the welcome window, not on top of it.
            return
        found = self.addons_page.usage_reminder()
        if found is not None:
            dialog = UsageReminderDialog(*found, self)
            dialog.exec()
            if dialog.stop_showing:
                self.settings_page.turn_off_usage_reminder()

    def _show_translator_panel(self) -> None:
        """The Add-ons tab, with the panel of the translator in use open: that is where the translation is set."""
        self._show_add_ons()
        self.addons_page.open_translator_panel()

    def _show_add_ons(self) -> None:
        self._show_tab("Add-ons")

    def _show_tab(self, name: str) -> None:
        """Shows a tab by its name in the sidebar (only for something the user pressed to go there, like a link). "show:..."
        is a link about one control: see _show_control."""
        if name.startswith("show:"):
            self._show_control(name[5:])
            return
        if name in MAIN_TAB_NAMES:
            tab_list, row = self.main_tab_list, MAIN_TAB_NAMES.index(name)
            changed = self._on_main_row_changed
        else:
            tab_list, row = self.bottom_tab_list, BOTTOM_TAB_NAMES.index(name)
            changed = self._on_bottom_row_changed
        tab_list.setCurrentRow(row)
        # Not left to the row-changed signal: it doesn't fire when this row is already the selected one.
        changed(row)
        tab_list.setFocus()

    def _refresh_guide_voices(self) -> None:
        try:
            voices = self.tts_service.list_numbered_voices()
        except RuntimeError:
            voices = []  # No speech engine on this system.
        self.help_page.set_voices(voices)

    def _show_control(self, key: str) -> None:
        """A link about one thing ("volume", "fullscreen", "ocr", "voices"): its tab, with a ring around it for a moment. "debug" is in a menu and a window of its own,
        so it is shown with a short guide instead."""
        if key == "debug":
            self._run_guide(guides.show_last_picture(self))
            return
        tab = {"volume": "Settings", "fullscreen": "Settings", "ocr": "Add-ons", "voices": "Voice Manager"}[key]
        self._show_tab(tab)  # The person pressed the link for it.

        def show() -> None:  # A moment later: the tab is seen first, then the ring (and it is laid out by then).
            if key == "volume":
                found = [self.settings_page._volume_slider]
                focus = found[0].slider()
            elif key == "ocr":
                found = self.addons_page.ocr_tiles()
                focus = found[0] if found else None
            else:
                focus = self.settings_page.fullscreen_mode_checkbox if key == "fullscreen" else self.voice_manager_page._list
                found = [focus]
            if focus is not None:
                focus.setFocus(Qt.FocusReason.OtherFocusReason)
            for widget in found:
                flash(widget)

        QTimer.singleShot(300, show)

    def start_guide(self, number: int) -> None:
        """A start guide, from the welcome window, the Help & Info tab or the end of the guide before it. One at a time."""
        if self._guide is not None:
            self._guide.close()
        self._run_guide(guides.start(self, number))

    def _run_guide(self, guide) -> None:
        """Keeps the guide that is up, and closes the one before it."""
        if self._guide is not None and self._guide is not guide:
            self._guide.close()
        self._guide = guide
        guide.finished.connect(lambda: self._guide is guide and setattr(self, "_guide", None))

    def _open_how_to_use(self) -> None:
        """The Full Written Guide window: one at a time (its button is greyed out while it is open, and pressing that brings
        it forward). It is a window of its own, so the app can be used while it is open, to follow along."""
        if self._how_to_use is not None:
            self._how_to_use.raise_()
            self._how_to_use.activateWindow()
            return
        window = HowToUseWindow(self.tts_service, self._hotkey_now, self._show_tab, self)
        self._how_to_use = window
        window.closed.connect(self._on_how_to_use_closed)
        self.help_page.set_how_to_use_open(True)
        window.show()
        window.raise_()
        window.activateWindow()

    def _hotkey_now(self, name: str) -> str | None:
        """The hotkey of that name as it is set now, in the form hotkey buttons are given ("num +", "ctrl+f5"), or None when
        it is not set. For the words of the written guide."""
        for entry in self._hotkey_entries():
            if entry.name() == name:
                return entry.get()
        return None

    def _on_how_to_use_closed(self) -> None:
        self._how_to_use = None
        self.help_page.set_how_to_use_open(False)

    def _on_main_row_changed(self, row: int) -> None:
        self._set_active_list(self.main_tab_list)
        self._show_page_for(self.main_tab_list, row)

    def _on_bottom_row_changed(self, row: int) -> None:
        self._set_active_list(self.bottom_tab_list)
        self._show_page_for(self.bottom_tab_list, row)

    # -- saving and unsaved changes ------------------------------------------

    @staticmethod
    def _this_screen() -> tuple[int, int]:
        """The size of the main screen now."""
        size = QGuiApplication.primaryScreen().geometry().size()
        return size.width(), size.height()

    def _set_layout_keys(self, keys: dict | None) -> None:
        """What the open layout says about its keys, for saving it."""
        self._layout_keys = keys

    def _current_layout(self) -> LayoutSnapshot:
        # The screen the layout is for: the one it was made or loaded for, else this one.
        width, height = self._this_screen()
        screen = self._layout_screen or {"width": width, "height": height}
        return LayoutSnapshot(
            screen=screen,
            keys=self._layout_keys,
            areas=self.read_areas_page.collect_snapshots(),
            pages=self.read_areas_page.pages(),
            text_replacement=self.text_replacements.to_dict(),
            text_filters=self.text_filters.settings.to_dict(),
            automations=self.automations.to_dict(),
        )

    def _mark_saved(self) -> None:
        self._saved_layout = layout_service.layout_to_dict(self._current_layout())
        self._update_save_button()

    def _unsaved_changes(self) -> dict[str, int]:
        """Number of changes per section since the last load or save; only
        sections with changes are included."""
        current = layout_service.layout_to_dict(self._current_layout())
        saved = self._saved_layout
        counts = {
            "Read Areas": _count_changed_items(saved.get("areas", []), current.get("areas", [])),
        }
        saved_rules = saved.get("text_replacement") or {}
        current_rules = current.get("text_replacement") or {}
        counts["Text Replacement"] = _count_changed_items(saved_rules.get("rules", []), current_rules.get("rules", []))
        counts["Text Replacement"] += len(_changed_settings(saved_rules, current_rules, ("rules",)))
        saved_filters = TextFilterSettings.from_dict(saved.get("text_filters")).to_dict()
        current_filters = current.get("text_filters") or {}
        counts["Text Filters"] = sum(1 for key, value in current_filters.items() if saved_filters.get(key) != value)
        saved_automations = saved.get("automations") or {}
        current_automations = current.get("automations") or {}
        counts["Automations"] = sum(
            _count_changed_items(saved_automations.get(key, []), current_automations.get(key, []))
            for key in ("area_combos", "detection_areas")
        ) + len(_changed_settings(saved_automations, current_automations, ("area_combos", "detection_areas")))
        # The tabs of the Read Areas (added, renamed, taken away, moved).
        if list(saved.get("pages", [])) != list(current.get("pages", [])):
            counts["Read Areas"] += 1
        return {section: count for section, count in counts.items() if count}

    def _unsaved_sentences(self) -> dict[str, list[str]]:
        """What changed since the last load or save, in plain sentences ("Added 1 area", "Read Area 1 hotkey was
        changed"), by the section they belong to."""
        current = layout_service.layout_to_dict(self._current_layout())
        saved = self._saved_layout
        sentences: list[str] = []
        groups: dict[str, list[str]] = {}

        saved_areas = {area.get("name"): area for area in saved.get("areas", [])}
        current_areas = {area.get("name"): area for area in current.get("areas", [])}
        added = [name for name in current_areas if name not in saved_areas]
        removed = [name for name in saved_areas if name not in current_areas]
        if added:
            sentences.append(_counted("Added", len(added), "area"))
        if removed:
            sentences.append(_counted("Removed", len(removed), "area"))
        other_settings = 0
        for name, area in current_areas.items():
            before = saved_areas.get(name)
            if before is None:
                continue
            changed = [key for key in area if area.get(key) != before.get(key)]
            if "hotkey" in changed:
                sentences.append(f"{name} hotkey was changed")
            if "region" in changed:
                sentences.append(f"{name} box was moved or resized")
            other_settings += len([key for key in changed if key not in ("hotkey", "region")])
        if other_settings:
            sentences.append(f"{other_settings} area setting{'s were' if other_settings != 1 else ' was'} changed")

        if list(saved.get("pages", [])) != list(current.get("pages", [])):
            sentences.append("The tabs were changed")
        groups["Read Areas"] = sentences
        sentences = []

        saved_rules = (saved.get("text_replacement") or {}).get("rules", [])
        current_rules = (current.get("text_replacement") or {}).get("rules", [])
        sentences += _item_sentences(saved_rules, current_rules, "text replacement rule")
        saved_on = (saved.get("text_replacement") or {}).get("enabled", True)
        current_on = (current.get("text_replacement") or {}).get("enabled", True)
        if saved_on != current_on:
            sentences.append("Text Replacement was turned " + ("on" if current_on else "off"))
        elif _changed_settings(saved.get("text_replacement") or {}, current.get("text_replacement") or {}, ("rules",)):
            sentences.append("A Text Replacement setting was changed")
        groups["Text Replacement"] = sentences
        sentences = []

        saved_filters = TextFilterSettings.from_dict(saved.get("text_filters")).to_dict()
        current_filters = current.get("text_filters") or {}
        filter_changes = sum(1 for key, value in current_filters.items() if saved_filters.get(key) != value)
        if filter_changes:
            sentences.append(f"{filter_changes} text filter setting{'s were' if filter_changes != 1 else ' was'} changed")
        groups["Text Filters"] = sentences
        sentences = []

        saved_automations = saved.get("automations") or {}
        current_automations = current.get("automations") or {}
        sentences += _item_sentences(saved_automations.get("area_combos", []), current_automations.get("area_combos", []), "area combo")
        sentences += _item_sentences(
            saved_automations.get("detection_areas", []), current_automations.get("detection_areas", []), "detection area"
        )
        changed_settings = _changed_settings(saved_automations, current_automations, ("area_combos", "detection_areas"))
        if any(key.startswith("auto_monitor") for key in changed_settings):
            sentences.append("Starting monitoring with a program was changed")
        if any(not key.startswith("auto_monitor") for key in changed_settings):
            sentences.append("Automation settings were changed")
        groups["Automations"] = sentences
        groups = {section: lines for section, lines in groups.items() if lines}
        return groups or {"Layout": ["Something was changed"]}

    def _update_window_title(self, unsaved: bool) -> None:
        """The title bar says which layout is open, like most programs do, with a * after it while it has unsaved
        changes."""
        name = os.path.basename(self.current_layout_path) if self.current_layout_path else ""
        title = f"{APP_TITLE} v{APP_VERSION}" + (f" - Layout: {name}[*]" if name else "")
        if self.windowTitle() != title:
            self.setWindowTitle(title)
        self.setWindowModified(unsaved and bool(name))

    def _update_save_button(self) -> None:
        try:
            unsaved = bool(self._unsaved_changes())
            self._update_window_title(unsaved)
        except RuntimeError:
            # The window's menu is already gone (the program is closing): nothing is left to update, and the
            # check must not go on failing twice a second.
            self._unsaved_check_timer.stop()

    def _on_save_layout(self) -> bool:
        """Save to the loaded layout's file, or ask where if there's none
        yet. Returns whether it saved."""
        if self.current_layout_path is None:
            return self._on_save_layout_as()
        return self._save_layout_to(self.current_layout_path)

    def _layout_folder(self) -> str:
        """Where the file windows for layouts open: the folder of the layout that is loaded, else the My Layouts folder."""
        if self.current_layout_path:
            folder = os.path.dirname(self.current_layout_path)
            if os.path.isdir(folder):
                return folder
        os.makedirs(MY_LAYOUTS_DIR, exist_ok=True)
        return MY_LAYOUTS_DIR

    def _on_save_layout_as(self) -> bool:
        start_path = self.current_layout_path or self._layout_folder()
        path, _ = QFileDialog.getSaveFileName(self, "Save Layout As", start_path, LAYOUT_FILE_FILTER)
        if not path:
            return False
        return self._save_layout_to(path)

    def _save_layout_to(self, path: str) -> bool:
        try:
            self._set_layout_keys(layout_service.save_native_layout(path, self._current_layout()))
        except OSError as error:
            logging.error("Couldn't save the layout %s: %s", path, error)
            QMessageBox.critical(self, "Save Layout", f"Couldn't save the layout:\n{error}")
            return False

        logging.info("Layout saved to %s", path)
        self.saves += 1
        self.current_layout_path = path
        self._remember_layout_path(path)
        self._mark_saved()
        self.layout_status.show_saved()
        self._finish_pending_merge(path)
        return True

    def notify_parts_fetched(self) -> None:
        """Get Missing Add-ons in a layout's panel brought voices or add-ons: every list that shows them is refreshed."""
        self.voice_manager_page.notify_voices_changed()
        self.addons_page.refresh_states()

    def _on_merge_ready(self, pending) -> None:
        """Merge was pressed on an update: the merged layout is opened here as it is (nothing is written to its file), so it can be looked at
        and saved, or left. Saving it is what makes it the new version."""
        if not self._confirm_discard_changes("merging"):
            return
        merged_layout = pending.layout()
        try:
            on_disk, _report = layout_service.load_layout(pending.path)
            with tempfile.TemporaryDirectory() as folder:
                temp = os.path.join(folder, "merged.json")
                layout_service.save_native_layout(temp, layout_service.layout_from_dict(merged_layout))
                loaded = self._load_layout_from_path(temp, silent=True)
        except (OSError, ValueError, KeyError) as error:
            QMessageBox.critical(self, "Merge", f"Couldn't open the merged layout:\n{error}")
            return
        if not loaded:
            return
        # It is the layout's own file that gets the save, and the file is as it was: everything the merge changed counts as unsaved.
        self.current_layout_path = pending.path
        self._remember_layout_path(pending.path)
        self._saved_layout = layout_service.layout_to_dict(on_disk)
        self._pending_merge = pending
        self._update_save_button()
        QMessageBox.information(
            self, "Merge Complete",
            f"The merge is done and the merged layout \"{os.path.splitext(os.path.basename(pending.path))[0]}\" is open now, but it is not saved yet.\n\n"
            "Look at it in Read Areas, then save it with File, Save (or File, Save As) to keep the merge. If you close without saving, your layout stays as it was.")

    def _finish_pending_merge(self, path: str) -> None:
        """The merged layout was saved: it is the new version of the shared layout now."""
        pending = self._pending_merge
        same = pending is not None and os.path.normcase(os.path.abspath(pending.path)) == os.path.normcase(os.path.abspath(path))
        if not same:
            return
        self._pending_merge = None
        try:
            layout_update_merge_service.finish(pending)
        except OSError:
            logging.warning("Couldn't note the merged layout as the new version", exc_info=True)
        threading.Thread(target=download_counter.report_download, args=(pending.entry.id, pending.version), daemon=True).start()
        self.my_layouts_tab.my_layouts.update_applied(path)
        self.layout_browser_tab.browser.update_applied()

    def _confirm_discard_changes(self, action: str) -> bool:
        """With unsaved changes, ask to save them first. action finishes the
        question, e.g. "closing". Returns whether to go ahead."""
        changes = self._unsaved_changes()
        if not changes:
            return True
        # Each section's name in bold, its changes in a list under it.
        parts = [
            f"<p style='margin-bottom:0'><b>{html.escape(section)}</b></p><ul style='margin-top:2px'>"
            + "".join(f"<li>{html.escape(line)}</li>" for line in lines)
            + "</ul>"
            for section, lines in self._unsaved_sentences().items()
        ]
        box = QMessageBox(
            QMessageBox.Icon.Question,
            "Unsaved Changes",
            f"<p><b>You have unsaved changes:</b></p>{''.join(parts)}<p>Do you want to save them before {action}?</p>",
            QMessageBox.StandardButton.Save | QMessageBox.StandardButton.Discard | QMessageBox.StandardButton.Cancel,
            self,
        )
        box.setTextFormat(Qt.TextFormat.RichText)
        box.setDefaultButton(QMessageBox.StandardButton.Save)
        box.exec()
        answer = box.standardButton(box.clickedButton())
        if answer == QMessageBox.StandardButton.Save:
            return self._on_save_layout()
        return answer == QMessageBox.StandardButton.Discard

    def closeEvent(self, event) -> None:
        # While updating, the question about unsaved changes was asked already (before the download): it is not asked a second time.
        asked = self._update_file_to_install is not None
        if self.my_layouts_tab.my_layouts.close_share_window() and (asked or self._confirm_discard_changes("closing")):
            logging.info("Closing the program")
            if self._update_file_to_install:
                try:
                    self_update_service.start_helper(self._update_file_to_install)
                except OSError as error:
                    # The program stays open, so nothing is lost: the update did not start and the person is told.
                    logging.error("The update helper could not be started: %s", error)
                    QMessageBox.critical(self, "Update", f"The update could not be started:\n{error}\n\nNothing was changed, and the program is still open.")
                    event.ignore()
                    return
            layout_guard_service.clear()  # A normal close: the layout did no harm.
            self._unsaved_check_timer.stop()
            self.automations_page.detections.shutdown()
            if self._debug_window is not None:
                self._debug_window.close()
            if self._how_to_use is not None:
                self._how_to_use.close()
            event.accept()
            # Closing the main window ends the program, whatever other window (a pop-up, an overlay) is
            # still open: left running, it would have nothing to show and nothing to stop it.
            QTimer.singleShot(0, QApplication.quit)
        else:
            event.ignore()

    def _open_last_layout(self, path: str, silent: bool) -> None:
        """Opens the layout of last time, with a note that says so until the program has run fine for a while."""
        layout_guard_service.mark(path)
        self._load_layout_from_path(path, silent=silent)
        QTimer.singleShot(layout_guard_service.SAFE_AFTER_SECONDS * 1000, layout_guard_service.clear)

    def _ask_about_crashing_layout(self, path: str) -> None:
        """The program closed unexpectedly right after opening this layout: the person says whether to try it again."""
        name = os.path.splitext(os.path.basename(path))[0]
        logging.warning("The last layout was not opened: the program closed unexpectedly after opening %s", path)
        box = QMessageBox(
            QMessageBox.Icon.Warning, "The last layout was not opened",
            f"{APP_TITLE} closed unexpectedly right after opening <b>{html.escape(name)}</b>, so it was not opened this time.",
            QMessageBox.StandardButton.NoButton, self)
        box.setTextFormat(Qt.TextFormat.RichText)
        again = box.addButton("Open It Anyway", QMessageBox.ButtonRole.AcceptRole)
        without = box.addButton("Start Without It", QMessageBox.ButtonRole.RejectRole)
        box.setDefaultButton(without)
        box.setEscapeButton(without)
        box.exec()
        layout_guard_service.clear()
        if box.clickedButton() is again:
            self._open_last_layout(path, silent=False)
        else:
            self._remember_layout_path("")  # Not tried again by itself; it can still be opened from My Layouts.

    def _load_dropped_layouts(self, paths: list[str]) -> None:
        """Layout files were dropped on the window: the ones not in the Layouts folder are moved into My Layouts first, after asking (a
        legacy one is copied). One normal layout is then opened. Several, or a legacy one, are only listed."""
        self.activateWindow()
        moved = ask_to_move(self, paths)
        if not moved:
            return
        my_layouts = self.my_layouts_tab.my_layouts
        my_layouts.show_new(moved[-1])
        if len(moved) > 1:
            my_layouts.say(f"{len(moved)} layouts are in My Layouts.")
            return
        if layout_library_service.is_old_layout(moved[0]):
            # Not opened by itself: its row in the list has the Convert button.
            my_layouts.say(f"{os.path.basename(moved[0])} is a legacy layout. Convert it to use it.")
            return
        if self._confirm_discard_changes("loading another layout"):
            self._load_layout_from_path(moved[0])

    def _on_load_layout(self) -> None:
        """File, Open Layout: the My Layouts tab, to pick a layout to open."""
        self._show_tab("My Layouts")
        self.my_layouts_tab.search.setFocus()

    def _show_layout_updates(self) -> None:
        """Show Me, in the Add-ons tab: the My Layouts tab opens at the first layout that has an update."""
        self._show_tab("My Layouts")
        self.my_layouts_tab.my_layouts.show_first_update()

    def _on_tab_layout_chosen(self, path: str) -> None:
        """A layout was opened from the My Layouts tab: it is loaded, and the tab stays (it says what was opened)."""
        QTimer.singleShot(0, lambda: self._open_layout_from_tab(path))

    def _open_layout_from_tab(self, path: str) -> None:
        if not self._confirm_discard_changes("loading another layout"):
            return
        page = self.my_layouts_tab.my_layouts
        name = os.path.splitext(os.path.basename(path))[0]
        page.say(f"Opening {name}...")
        step = page.show_loading(path)

        def load() -> None:
            if self._load_layout_from_path(path, step=step):
                page.say(f"Opened {name}. Go to Read Areas to use it.")
                page.reload()
            else:
                page.say("")
                page.hide_loading()

        QTimer.singleShot(50, load)  # After the line has been drawn: loading holds the window up.

    def _on_layout_renamed(self, old: str, new: str) -> None:
        """The open layout (or the one to open at the next start) follows its file to the new name."""
        def same(path: str | None) -> bool:
            return bool(path) and os.path.normcase(os.path.abspath(path)) == os.path.normcase(os.path.abspath(old))

        if same(self.current_layout_path):
            self.current_layout_path = new
            self._update_save_button()
        if same(self.app_settings.last_layout_path):
            self._remember_layout_path(new)

    def _on_new_layout(self) -> None:
        """Starts again with nothing in it: no areas, no rules, no automations."""
        if self._confirm_discard_changes("starting a new layout"):
            self._clear_layout()

    def _on_new_layout_in_my_layouts(self) -> None:
        """New Layout in the My Layouts tab: an empty one is saved there under a free name, and is the open layout."""
        if not self._confirm_discard_changes("starting a new layout"):
            return
        folder = layout_library_service.MY_LAYOUTS_FOLDER
        name, number = "New Layout", 0
        while os.path.exists(os.path.join(folder, f"{name}.json")):
            number += 1
            name = f"New Layout {number}"
        self._clear_layout()
        layout_library_service.make_folders()
        path = os.path.join(folder, f"{name}.json")
        if self._save_layout_to(path):
            self.my_layouts_tab.my_layouts.name_new(path)
            self.layouts_made += 1
            self._flash_layout_tabs()

    def _clear_layout(self) -> None:
        self.read_areas_page.clear_areas()
        self.text_replacements.load_dict({"rules": []})
        self.text_replacement_page.refresh()
        self.text_filters.load(TextFilterSettings())
        self.text_filters_page.refresh()
        self.automations.load_dict({})
        self.automations_page.refresh()
        self._layout_screen = None
        self._set_layout_keys(None)
        self.current_layout_path = None
        self._remember_layout_path("")
        self._mark_saved()

    def _ask_about_program(self, path: str) -> None:
        """A layout from the Layout Browser that starts monitoring when a program runs: says so, once, and lets the person pick their
        own program, turn it off, or leave it. Pressing Change Program takes them to that setting in Automations, step by step.
        What they choose is written into the layout file right away."""
        program = self.automations.auto_monitor_program
        if not (self.automations.auto_monitor and program) or not layout_catalog_service.program_check_needed(path):
            return
        layout_catalog_service.mark_program_checked(path)
        box = QMessageBox(self)
        box.setWindowTitle("Auto-Start")
        box.setIcon(QMessageBox.Icon.Question)
        box.setTextFormat(Qt.TextFormat.RichText)
        box.setText(f"This layout starts automations monitoring when you open <b>{html.escape(program)}</b>.")
        box.setInformativeText("Is your game's file named differently?")
        change = box.addButton("Change Program...", QMessageBox.ButtonRole.AcceptRole)
        turn_off = box.addButton("Turn Off", QMessageBox.ButtonRole.DestructiveRole)
        box.addButton("OK", QMessageBox.ButtonRole.RejectRole)
        box.setDefaultButton(change)
        box.exec()
        if box.clickedButton() is change:
            self._program_answer_path = path
            self.main_tab_list.setCurrentRow(MAIN_TAB_NAMES.index("Automations"))
            self.automations_page.show_program_setting()
        elif box.clickedButton() is turn_off:
            self._program_answer_path = path
            self.automations_page.detections.turn_off_auto_monitor()

    def _save_program_answer(self) -> None:
        """The first change of the program, or of starting with it, after the question about it: only that is saved to the layout
        file, so other changes stay unsaved."""
        path, self._program_answer_path = self._program_answer_path, None
        if path is None or path != self.current_layout_path:
            return
        choice = [self.automations.auto_monitor, self.automations.auto_monitor_program]
        layout_catalog_service.set_program_choice(path, choice)
        saved = self._saved_layout.get("automations")
        if saved is not None:
            saved["auto_monitor"], saved["auto_monitor_program"] = choice
        self._update_save_button()

    def _offer_scaling(self, snapshot: LayoutSnapshot, fit: bool = False, path: str = "") -> bool:
        """A layout made for another screen size (or another number of screens): lets the person pick how to fit it to this
        computer, seeing each way (with `fit`, Scale to fit is done without asking). Returns whether the boxes were moved and that is not
        saved yet. A layout in the Layouts folder (`path`) is saved fitted, as the Fix button of My Layouts does (the original is kept),
        so My Layouts stops saying it needs resizing: the answer is then False, since there is nothing unsaved."""
        made_for = layout_service.screen_size(snapshot)
        here = self._this_screen()
        screens = this_computer_screens()
        if made_for is None or matches_this_computer(snapshot.screen, screens):
            return False
        in_library = bool(path) and layout_library_service.is_inside_layouts(path)
        if fit:
            choice = (layout_service.FIT_SAME, screens, 0, 0) if int((snapshot.screen or {}).get("screens", 1)) > 1 else (
                layout_service.FIT_STRETCH, screens, 0, main_screen_index(screens))
        else:
            dialog = FitLayoutDialog(self, snapshot, here, "Use This and Save" if in_library else "Use This")
            if dialog.exec() != QDialog.DialogCode.Accepted:
                return False
            choice = (dialog.mode, dialog.screens, dialog.pick, dialog.target)
        saved = False
        if in_library:
            try:
                layout_library_service.fit_to_screen(path, here, *choice)  # The file is fitted; the original is kept.
                saved = True
            except (OSError, ValueError, KeyError) as error:
                logging.warning("Couldn't save the fitted layout %s: %s", path, error)  # It is then fitted in memory, unsaved.
        layout_service.scale_to_screen(snapshot, here, *choice)
        return not saved

    def _load_layout_from_path(
        self, path: str, silent: bool = False, fit: bool = False, step: Callable[[], None] = lambda: None,
    ) -> bool:
        """Loads a layout file and applies it to the UI. Used both by the
        Load button (silent=False: file-picked by the user, so errors and the
        legacy-import summary are worth a dialog) and by the startup
        auto-reload of the last layout (silent=True: happens on every
        launch, so a missing/corrupted file should just leave the app empty
        instead of greeting the user with a popup).
        step: called between the parts of the loading, to show that it is going on."""
        self._pending_merge = None  # Another layout is opened: a merge that was not saved is let go.
        try:
            snapshot, report = layout_service.load_layout(path)
        except (OSError, ValueError, KeyError) as error:
            logging.warning("Couldn't load the layout %s: %s", path, error)
            if not silent:
                QMessageBox.critical(self, "Load Layout", f"Couldn't load this layout:\n{error}")
            return False

        scaled = False
        unscaled = layout_service.layout_to_dict(snapshot) if report is None else None
        if not silent:
            scaled = self._offer_scaling(snapshot, fit, path)
        step()
        self._layout_screen = snapshot.screen
        self._set_layout_keys(snapshot.keys)
        self.read_areas_page.clear_areas()
        self.read_areas_page.set_pages(snapshot.pages)

        skipped_hotkeys = []
        for area in snapshot.areas:
            step()
            row = self.read_areas_page.add_area_from_snapshot(area)
            if area.hotkey and not row.apply_saved_hotkey(area.hotkey):
                # With the name of the tab (group) the area is in, when there is more than one.
                tab = snapshot.pages[area.page] if len(snapshot.pages) > 1 and 0 <= area.page < len(snapshot.pages) else ""
                skipped_hotkeys.append(f"{area.name} ({tab})" if tab else area.name)

        step()
        self.text_replacements.load_dict(snapshot.text_replacement)
        self.text_replacement_page.refresh()
        self.text_filters.load(TextFilterSettings.from_dict(snapshot.text_filters))
        self.text_filters_page.refresh()
        # After the areas, so combo steps find the areas they read.
        step()
        self.automations.load_dict(snapshot.automations)
        step()
        self.automations_page.refresh()
        step()

        if report is None:
            self.current_layout_path = path
            self._remember_layout_path(path)
            if not silent:
                layout_library_service.note_opened(path)  # My Layouts shows when it was last used.
            self._mark_saved()
            if scaled and unscaled is not None:
                # The boxes were moved to fit this screen: that is a change to the file until it is saved, so closing asks about it
                # (otherwise the next start would load the file as it was, for the other screen).
                self._saved_layout = unscaled
                self._update_save_button()
        else:
            # A file from the older version is never saved into: it stays as it is. The layout has no file of its own
            # yet (saving asks where to put it), and counts as unsaved, so closing the program asks about it.
            self.current_layout_path = None
            self._remember_layout_path("")
            self._saved_layout = layout_service.layout_to_dict(layout_service.LayoutSnapshot(areas=[]))
            self._update_save_button()
        logging.info("Layout loaded from %s: %d area(s)", path, len(snapshot.areas))

        if not silent:
            self._flash_layout_tabs()
            self._show_import_summary(report, skipped_hotkeys, path)
            if report is None:
                self._ask_about_program(path)
        # Even on the automatic startup load: refused pictures are reported
        # whenever it happens.
        self._handle_refused_pictures(is_previous_version=report is not None, layout_name=os.path.basename(path))
        return True

    def _handle_refused_pictures(self, is_previous_version: bool, layout_name: str = "") -> None:
        """Detection pictures that weren't safe or readable were never
        loaded. List them; the ones left ticked are deleted for good. A
        previous version's layout kept its pictures as separate files, so
        those files are what get deleted."""
        refused = [d for d in self.automations.detections if d.picture_problem]
        if not refused:
            return
        dialog = RefusedPicturesDialog(
            [(d.name, d.picture_problem, d.refused_file or layout_name) for d in refused], self
        )
        dialog.exec()
        to_delete = [refused[index] for index in dialog.ticked()]
        for detection in to_delete:
            detection.delete_refused_picture()
        if to_delete and not is_previous_version:
            self._save_layout_to(self.current_layout_path)

    def _show_import_summary(self, report, skipped_hotkeys: list[str], path: str = "") -> None:
        messages = []
        if report is not None and report.unmatched_voices:
            lines = "\n".join(f"  {area}: {voice}" for area, voice in report.unmatched_voices)
            messages.append(
                "These areas had a voice this app can't use, so they use the default voice. Pick another one for "
                f"each:\n{lines}"
            )
        if report is not None and report.notes:
            lines = "\n".join(f"  {note}" for note in report.notes)
            messages.append(f"Not carried over from the older layout file:\n{lines}")
        if skipped_hotkeys:
            lines = "\n".join(f"  • {name}" for name in skipped_hotkeys)
            messages.append(f"These areas' hotkeys couldn't be carried over and need to be set again:\n{lines}")
        if report is None:
            if messages:
                QMessageBox.information(self, "Layout Loaded", "\n\n".join(messages))
            return
        # A layout from the older version: say so, and ask whether to save it as a new file now.
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Icon.Information)
        box.setWindowTitle("Old Layout Opened")
        box.setText("This layout file is from an older version of GameTextReader.")
        explanation = (
            "This version saves layouts in a new way. You can save it as a new file, and the old file stays exactly "
            "as it is. Or you can replace the old file, but then the older version of GameTextReader can't open it "
            "any more.\n\n"
            "Would you like to save it now?"
        )
        box.setInformativeText("\n\n".join([*messages, explanation]))
        save = box.addButton("Save as New File...", QMessageBox.ButtonRole.AcceptRole)
        replace = box.addButton("Replace the Old File", QMessageBox.ButtonRole.DestructiveRole) if path else None
        box.addButton("Not Now", QMessageBox.ButtonRole.RejectRole)
        box.setDefaultButton(save)
        box.exec()
        if box.clickedButton() is save:
            self._on_save_layout_as()
        elif replace is not None and box.clickedButton() is replace:
            answer = QMessageBox.question(
                self,
                "Replace the Old File",
                f"Replace {os.path.basename(path)} with the new kind of layout file?\n\n"
                "The older version of GameTextReader can't open it after this.",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if answer == QMessageBox.StandardButton.Yes:
                self._save_layout_to(path)


def _counted(verb: str, count: int, thing: str) -> str:
    return f"{verb} {count} {thing}{'s' if count != 1 else ''}"


def _item_sentences(saved: list, current: list, thing: str) -> list[str]:
    """"Added 1 area combo", "Removed 2 ...", "1 ... was changed" for two lists of saved items."""
    remaining = [json.dumps(item, sort_keys=True) for item in saved]
    new = []
    for item in current:
        key = json.dumps(item, sort_keys=True)
        if key in remaining:
            remaining.remove(key)
        else:
            new.append(item)
    changed = min(len(new), len(remaining))
    added, removed = len(new) - changed, len(remaining) - changed
    sentences = []
    if added:
        sentences.append(_counted("Added", added, thing))
    if removed:
        sentences.append(_counted("Removed", removed, thing))
    if changed:
        sentences.append(f"{changed} {thing}{'s were' if changed != 1 else ' was'} changed")
    return sentences


def _changed_settings(saved: dict, current: dict, skip: tuple[str, ...] = ()) -> list[str]:
    """The names of the settings of a part of the layout that differ between what was saved and what is now, except the lists named in
    `skip` (those are counted by their items). Every setting counts, so a new one is never forgotten."""
    return [key for key in {*saved, *current} if key not in skip and saved.get(key) != current.get(key)]


def _count_changed_items(saved: list, current: list) -> int:
    """How many items were added, removed or edited between two lists of
    saved items (an edited item counts once)."""
    remaining = [json.dumps(item, sort_keys=True) for item in saved]
    unchanged = 0
    for item in current:
        key = json.dumps(item, sort_keys=True)
        if key in remaining:
            remaining.remove(key)
            unchanged += 1
    return max(len(saved), len(current)) - unchanged


def _dropped_layout_paths(mime_data) -> list[str]:
    """The layout files being dragged in: all of them have to be local .json files (else an empty list)."""
    if mime_data is None or not mime_data.hasUrls():
        return []
    urls = mime_data.urls()
    if not urls or not all(url.isLocalFile() and url.toLocalFile().lower().endswith(".json") for url in urls):
        return []
    return [url.toLocalFile() for url in urls]

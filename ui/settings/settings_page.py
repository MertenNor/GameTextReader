"""The Settings page: app-wide settings, as opposed to the per-area settings of the Read Areas page. It is a search
box on top, then "islands" (white rounded cards, see SettingsPage._island) in two columns, and one full-width island
under them:
  left column:  General, Alerts on the Screen, Areas and Capture
  right column: Global Hotkeys (with the All Hotkeys panel), Appearance
  full width:   Updates
The search box hides the settings, and the islands left with none, that don't match what is typed."""
from collections.abc import Callable
import html
import logging
import os
import re

from PySide6.QtCore import QEasingCurve, QPropertyAnimation, Qt, QTimer, QUrl, Signal
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent, QDesktopServices, QGuiApplication
from PySide6.QtWidgets import (
    QRadioButton,
    QAbstractButton,
    QApplication,
    QCheckBox,
    QComboBox,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QVBoxLayout,
    QWidget,
)

from constants import APP_DIR, APP_VERSION, COUNTERS_AVAILABLE, RELEASES_URL
from services.layouts import download_counter
from services.hotkeys import gamepad_service
from services.system import sound_service
from services.hotkeys import hotkey_layout
from services.ocr.ocr_preferences import OcrPreferences
from services.system.app_settings_service import AppSettings
from services.hotkeys.hotkey_service import HotkeyService
from services.automation.read_service import NO_TEXT_MESSAGE as DEFAULT_NO_TEXT_MESSAGE
from services.speech.tts_service import DEFAULT_VOLUME, TtsService
from ui.help.shortcuts_dialog import ShortcutsDialog
from ui.widgets.offline_note import OfflineNote
from ui.hotkeys.action_hotkey import ActionHotkey
from ui.settings.changelog_dialog import ChangelogDialog
from ui import screens
from ui.widgets import island
from ui.settings.ignore_screens_section import IgnoreScreensSection
from ui.settings.hotkeys_panel import HotkeyEntry, HotkeysPanel
from ui.widgets.island import build_island
from ui.widgets import banner as banner_module
from ui.widgets.banner import Banner
from ui.constants import ERROR_TEXT_STYLE, SCROLL_DELAY_MS, SCROLL_GLIDE_MS, SECONDARY_TEXT_STYLE, SUCCESS_TEXT_STYLE, UPDATE_DOT_COLOR
from ui.hotkeys.hotkey_button import format_hotkey, refresh_hotkey_buttons
from ui.settings.notice_placement import NoticePlacement
from ui.widgets.step_slider import StepSlider
from ui.widgets.wrapping_check_box import WrappingCheckBox

# Lines an explanation up with its checkbox's text.
EXPLANATION_INDENT = 22
# Width of the name before each hotkey button, so the buttons line up.
HOTKEY_LABEL_WIDTH = 150



# Other words a person may search for, to find an island: what it is called in other programs or what it looks like.
# What each row of the Updates island is called on screen. "Add-ons" alone could mean all the add-ons there are, and what is checked is
# only the ones that are installed (the same for voices and layouts).
UPDATE_ROW_NAMES = {"Add-ons": "Installed Add-ons", "Voices": "Installed Voices", "Layouts": "Installed Layouts"}

SEARCH_WORDS = {
    "Alerts on the Screen": "overlay banner notification notice popup pop-up message on screen",
}


class SettingsPage(QWidget):
    # Any setting on this page was changed by the user (so it can be saved).
    changed = Signal()
    screens_changed = Signal(bool)  # The screens are not the ones that were known (True), or are again (False).
    # The Stop Reading / Pause / Resume hotkeys were pressed. Whoever owns
    # the reading (the main window) acts on them.
    stop_requested = Signal()
    pause_requested = Signal()
    # The Area Editor hotkey was pressed: the editor opens, or closes when it is open.
    area_editor_requested = Signal()
    # "Check Now" in Updates was pressed.
    check_updates_requested = Signal()
    # "Latest Changes" in Updates was pressed: show the window of what the last check found again.
    latest_changes_requested = Signal()
    # The page was opened and glided down to the waiting update: the dot on its tab has done its job.
    updates_seen = Signal()

    def __init__(
        self,
        tts_service: TtsService | None = None,
        hotkey_service: HotkeyService | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)

        self.tts_service = tts_service
        self.hotkey_service = hotkey_service
        self._applying = False
        # Which OCR engine reads, and its options: chosen on the Add-ons page, in each engine's panel.
        self.ocr = OcrPreferences()
        self.ocr.subscribe_saved(self._emit_changed)
        # Looks at the language about to be translated from, against the OCR language, when an area is read:
        # (language code, the area's OCR engine) -> False when the user cancelled. Set by the main window.
        self.language_check = None

        # The page's own controls sit in _content, so the OCR Language Packs
        # panel can slide in over them from the right.
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        scroll = QScrollArea(self)
        self._scroll = scroll
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        outer.addWidget(scroll)
        self._content = QWidget(scroll)
        scroll.setWidget(self._content)
        self._content.setObjectName("settingsContent")
        self._content.setStyleSheet("#settingsContent { background-color: #f7f9fb; }")
        # The two columns of islands, with the Updates island across the whole width under them.
        page = QVBoxLayout(self._content)
        page.setContentsMargins(18, 14, 18, 20)
        page.setSpacing(14)
        columns = QHBoxLayout()
        columns.setSpacing(14)
        # Search: hides the settings that don't match what is typed, and the islands left with none.
        self._islands: list[tuple[QFrame, QVBoxLayout, str]] = []
        self._search = QLineEdit(self)
        self._search.setPlaceholderText("Search settings...")
        self._search.setAccessibleName("Search settings")
        self._search.setAccessibleDescription("Type to show only the settings that match. Clear it to show all")
        self._search.setClearButtonEnabled(True)
        self._search.textChanged.connect(self._apply_search)
        page.addWidget(self._search)
        self._no_results = QLabel("No settings match.", self)
        self._no_results.setStyleSheet(SECONDARY_TEXT_STYLE)
        self._no_results.hide()
        page.addWidget(self._no_results)
        # Said to screen readers a moment after the typing stops, not at every key.
        self._search_announce = QTimer(self)
        self._search_announce.setSingleShot(True)
        self._search_announce.setInterval(600)
        self._search_announce.timeout.connect(self._announce_search)
        self._search_count = 0
        page.addLayout(columns)
        # The left column is built first, so Tab and screen readers go down it
        # before the right one.
        left = self._column(columns)
        right = self._column(columns)

        # -- left: General
        reading = self._island("General", left)
        reading.addLayout(self._build_volume_row())
        # The search box is the first control on the page (where keyboard focus lands on entering it).
        self.first_focus_widget = self._search
        self.announce_no_text = True
        self.announce_no_text_checkbox = WrappingCheckBox("Announce If No Text Was Detected", self)
        self.announce_no_text_checkbox.setAccessibleDescription(
            'Say "No text found" when a read finds no text, instead of staying silent'
        )
        self.announce_no_text_checkbox.setChecked(self.announce_no_text)
        self.announce_no_text_checkbox.toggled.connect(self._on_announce_no_text_changed)
        # Beside it: what is said (the default unless the user writes their own).
        self.no_text_message = DEFAULT_NO_TEXT_MESSAGE
        announce_row = QHBoxLayout()
        announce_row.addWidget(self.announce_no_text_checkbox)
        self.no_text_message_edit = QLineEdit(DEFAULT_NO_TEXT_MESSAGE, self)
        self.no_text_message_edit.setAccessibleName("What is said when no text was detected")
        self.no_text_message_edit.setPlaceholderText(DEFAULT_NO_TEXT_MESSAGE)
        self.no_text_message_edit.editingFinished.connect(self._on_no_text_message_changed)
        announce_row.addWidget(self.no_text_message_edit, 1)
        reading.addLayout(announce_row)
        self.always_translate = False
        self.always_translate_checkbox = WrappingCheckBox("Always Translate", self)
        self.always_translate_checkbox.toggled.connect(self._on_always_translate_changed)
        # The grey words under it are what a screen reader hears with it too.
        reading.addLayout(self._with_explanation(
            self.always_translate_checkbox,
            "Translates what every area reads, even the areas that don't have Translate ticked. "
            "Needs a translator, set up in the Add-ons tab.",
        ))

        # -- left: Alerts on the Screen
        alerts = self._island("Alerts on the Screen", left)
        self.status_on_screen = False
        self.status_on_screen_checkbox = WrappingCheckBox("Show Reading and Generating on the Screen", self)
        self.status_on_screen_checkbox.setChecked(False)
        self.status_on_screen_checkbox.setAccessibleDescription(
            "Shows a small bar with what the app is doing, like Reading or Generating, on top of the screen. "
            "It never takes the keyboard or the mouse"
        )
        self.status_on_screen_checkbox.toggled.connect(self._on_status_on_screen_changed)
        alerts.addWidget(self.status_on_screen_checkbox)
        # Where on-screen notices show (this bar and the Hotkeys On / Off banner).
        self.notice_position: list = []
        self._placement = NoticePlacement()
        self._placement.placed.connect(self._on_notice_placed)
        self._placement.default_requested.connect(self._on_reset_placement)
        self._placement.cancelled.connect(lambda: self.edit_placement_button.setFocus())
        placement_row = QHBoxLayout()
        self.edit_placement_button = QPushButton("Edit Placement...", self)
        self.edit_placement_button.setAccessibleDescription(
            "Shows a stand-in for the notice that you drag to where notices should show on the screen"
        )
        self.edit_placement_button.clicked.connect(self._on_edit_placement)
        placement_row.addWidget(self.edit_placement_button)
        self.reset_placement_button = QPushButton("Reset Placement", self)
        self.reset_placement_button.setAccessibleDescription("Show notices at the top middle of the screen again")
        self.reset_placement_button.clicked.connect(self._on_reset_placement)
        placement_row.addWidget(self.reset_placement_button)
        placement_row.addStretch()
        alerts.addLayout(placement_row)
        # Brightness: the notification shows while the slider is moved, to see it; Set puts it away again.
        self.notice_brightness = 100
        self._preview_banner = Banner()
        brightness_row = QHBoxLayout()
        brightness_row.addWidget(QLabel("Brightness:", self))
        self.brightness_slider = StepSlider(banner_module.MIN_BRIGHTNESS, 100, 5, 10, self, "%", "Notification brightness")
        self.brightness_slider.set_value(100)
        self.brightness_slider.value_changed.connect(self._on_brightness_changed)
        self._preview_timer = QTimer(self)
        self._preview_timer.setSingleShot(True)
        self._preview_timer.setInterval(1500)
        self._preview_timer.timeout.connect(self._preview_banner.hide)
        self.brightness_slider.slider().sliderReleased.connect(self._preview_banner.hide)
        self.brightness_slider.setMaximumWidth(160)
        brightness_row.addWidget(self.brightness_slider)
        brightness_row.addStretch()
        alerts.addLayout(brightness_row)
        self.monitoring_notice = True
        self.monitoring_notice_checkbox = WrappingCheckBox("Notification when Monitoring is On / Off", self)
        self.monitoring_notice_checkbox.setChecked(True)
        self.monitoring_notice_checkbox.setAccessibleDescription(
            "Shows the banner and plays the sound (as chosen under Global Hotkeys) when monitoring of detection areas "
            "starts or stops"
        )
        self.monitoring_notice_checkbox.toggled.connect(self._on_monitoring_notice_changed)
        alerts.addWidget(self.monitoring_notice_checkbox)
        # The reminder at start about what the online services may charge.
        self.usage_reminder = True
        self.hotkey_tip_seen = False
        self.usage_reminder_checkbox = WrappingCheckBox("Remind Me About Online Services When the App Starts", self)
        self.usage_reminder_checkbox.setChecked(True)
        self.usage_reminder_checkbox.setAccessibleDescription(
            "A notice at start lists the online services that are enabled, with buttons to their usage and billing pages"
        )
        self.usage_reminder_checkbox.toggled.connect(self._on_usage_reminder_toggled)
        alerts.addWidget(self.usage_reminder_checkbox)
        # The rare thank-you window with a Buy me a coffee button.
        self.support_reminder = True
        self.support_reminder_checkbox = WrappingCheckBox("Show Support Reminder", self)
        self.support_reminder_checkbox.setChecked(True)
        self.support_reminder_checkbox.setAccessibleDescription(
            "A small window, very rarely, that says thank you and has a button for supporting the developer. Never while reading")
        self.support_reminder_checkbox.toggled.connect(self._on_support_reminder_toggled)
        alerts.addWidget(self.support_reminder_checkbox)
        # The anonymous counters.
        self.send_counters = True
        self.send_counters_checkbox = WrappingCheckBox("Count Downloads and Installs (anonymous)", self)
        self.send_counters_checkbox.setChecked(True)
        self.send_counters_checkbox.setAccessibleDescription(
            "Lets the developer see how many times layouts, updates and add-ons were downloaded. Only a random ID made on this "
            "computer is sent, no name and nothing from your screen. Turn it off and nothing is sent")
        self.send_counters_checkbox.toggled.connect(self._on_send_counters_toggled)
        self.send_counters_checkbox.setVisible(COUNTERS_AVAILABLE)  # A version without a counting service has nothing to switch off.
        alerts.addWidget(self.send_counters_checkbox)

        # -- left: Areas and Capture
        capture = self._island("Areas and Capture", left)
        self.fullscreen_mode = False
        self.fullscreen_mode_checkbox = WrappingCheckBox("Fullscreen Mode", self)
        self.fullscreen_mode_checkbox.toggled.connect(self._on_fullscreen_mode_changed)
        capture.addLayout(self._with_explanation(
            self.fullscreen_mode_checkbox,
            "For reading text from fullscreen programs (games, for example), where the capture otherwise comes out black. "
            "Might work better with Freeze Screen on.",
            experimental=True,
        ))
        self.close_editor_on_outside_click = False
        self.close_editor_checkbox = WrappingCheckBox("Close the Area Editor when Clicking Outside the Toolbar and Area Boxes", self)
        self.close_editor_checkbox.setAccessibleDescription(
            "A click on empty space in the Area Editor closes it, like Done does. Off by default"
        )
        self.close_editor_checkbox.toggled.connect(self._on_close_editor_changed)
        capture.addWidget(self.close_editor_checkbox)
        # The settings for picking a detection area (the main window puts them in).
        self._subheading("When Picking a Detection Area", capture)
        self._detection_slot = QVBoxLayout()
        capture.addLayout(self._detection_slot)


        # -- right: Appearance
        appearance = self._island("Appearance", right)
        self.sidebar_icons = False
        self.sidebar_icon_side = "left"
        self.sidebar_icons_checkbox = WrappingCheckBox("Show Icons on the Tabs", self)
        self.sidebar_icons_checkbox.setAccessibleDescription(
            "Shows a small picture before or after the name of each tab in the left sidebar"
        )
        self.sidebar_icons_checkbox.toggled.connect(self._on_sidebar_changed)
        appearance.addWidget(self.sidebar_icons_checkbox)
        side_row = QHBoxLayout()
        side_row.addWidget(QLabel("Icons Are On the:", self))
        self._sidebar_side_combo = QComboBox(self)
        self._sidebar_side_combo.setAccessibleName("Icons are on the")
        self._sidebar_side_combo.addItem("Left", "left")
        self._sidebar_side_combo.addItem("Right", "right")
        self._sidebar_side_combo.currentIndexChanged.connect(self._on_sidebar_changed)
        side_row.addWidget(self._sidebar_side_combo)
        side_row.addStretch()
        appearance.addLayout(side_row)

        # -- right: Global Hotkeys
        hotkeys = self._island("Global Hotkeys", right)
        # The master hotkey turns every other hotkey on or off.
        self.master_hotkey: ActionHotkey | None = None
        self.hotkeys_on = True
        self.master_sound = True
        self.master_sound_volume = 100
        self.master_banner = True
        self._banner = Banner()
        self.stop_hotkey: ActionHotkey | None = None
        self.pause_hotkey: ActionHotkey | None = None
        self.edit_area_hotkey: ActionHotkey | None = None
        if hotkey_service is not None:
            self.stop_hotkey = self._add_action_hotkey_row(
                hotkeys, "Stop Reading", "Set a hotkey that stops whatever is being read right away"
            )
            self.stop_hotkey.triggered.connect(self.stop_requested)
            self.pause_hotkey = self._add_action_hotkey_row(
                hotkeys, "Pause / Resume", "Set a hotkey that pauses speech, and continues it when pressed again"
            )
            self.pause_hotkey.triggered.connect(self.pause_requested)
            self.edit_area_hotkey = self._add_action_hotkey_row(
                hotkeys, "Area Editor", "Set a hotkey that opens the Area Editor, and closes it when it is open"
            )
            self.edit_area_hotkey.triggered.connect(self.area_editor_requested)
            self.master_hotkey = self._add_action_hotkey_row(
                hotkeys, "Master", "Set a hotkey that turns every other hotkey on or off", "Master Hotkey"
            )
            self.master_hotkey.triggered.connect(self._on_master_triggered)
            self.master_hotkey.changed.connect(self._on_master_hotkey_changed)
            # What happens when the master hotkey turns the others on or off, side by side.
            master_options = QHBoxLayout()
            self.master_sound_checkbox = QCheckBox("Play Sound", self)
            self.master_sound_checkbox.setAccessibleDescription("Play a sound when hotkeys turn on or off")
            self.master_sound_checkbox.setChecked(True)
            self.master_sound_checkbox.toggled.connect(self._on_master_options_changed)
            master_options.addWidget(self.master_sound_checkbox)
            self.master_sound_slider = StepSlider(0, 100, 5, 25, self, "%", "Volume of the hotkeys on and off sound")
            self.master_sound_slider.setMinimumWidth(120)
            self.master_sound_slider.set_value(100)
            master_options.addWidget(self.master_sound_slider)
            self.master_banner_checkbox = QCheckBox("Show Banner", self)
            self.master_banner_checkbox.setAccessibleDescription("Show a banner on the screen when hotkeys turn on or off")
            self.master_banner_checkbox.setChecked(True)
            self.master_banner_checkbox.toggled.connect(self._on_master_options_changed)
            self.master_sound_slider.value_changed.connect(self._on_master_options_changed)
            master_options.addWidget(self.master_banner_checkbox)
            master_options.addStretch()
            hotkeys.addLayout(master_options)

        self._subheading("Hotkey Options", hotkeys)
        # How a controller's buttons are shown in hotkeys.
        self.controller_style = "auto"
        style_row = QHBoxLayout()
        style_row.addWidget(QLabel("Controller Buttons Look Like:", self))
        self._controller_style_combo = QComboBox(self)
        self._controller_style_combo.setAccessibleName("Controller buttons look like")
        self._controller_style_combo.setAccessibleDescription(
            "How a controller's buttons are shown in hotkeys: Automatic uses the kind of controller you press"
        )
        for text, value in (("Automatic", "auto"), ("Xbox", "xbox"), ("PlayStation", "playstation")):
            self._controller_style_combo.addItem(text, value)
        self._controller_style_combo.currentIndexChanged.connect(self._on_controller_style_changed)
        style_row.addWidget(self._controller_style_combo)
        style_row.addStretch()
        hotkeys.addLayout(style_row)

        # Whose names the keys of a hotkey are shown with. The keys that work are the same whichever is picked.
        self.key_names_keyboard = ""
        names_row = QHBoxLayout()
        names_row.addWidget(QLabel("Key Names on Hotkeys:", self))
        self._key_names_combo = QComboBox(self)
        self._key_names_combo.setAccessibleName("Key names on hotkeys")
        self._key_names_combo.setAccessibleDescription(
            "Which keyboard's key names hotkeys are shown with. The keys that work are the same either way")
        self._key_names_combo.addItem("Follow Windows (current)", "")
        for identifier, name in hotkey_layout.installed_keyboards():
            self._key_names_combo.addItem(name, identifier)
        self._key_names_combo.currentIndexChanged.connect(self._on_key_names_changed)
        names_row.addWidget(self._key_names_combo)
        names_row.addStretch()
        hotkeys.addLayout(names_row)
        names_hint = QLabel("Only the names shown change, such as SKIFT or SHIFT. The keys that work stay the same.", self)
        names_hint.setWordWrap(True)
        names_hint.setStyleSheet("color: #5d6671;")
        hotkeys.addWidget(names_hint)

        self.allow_mouse_left_right = False
        self.allow_mouse_checkbox = WrappingCheckBox("Allow Left and Right Mouse Buttons as Hotkeys", self)
        self.allow_mouse_checkbox.setAccessibleDescription(
            "When setting a hotkey, a left or right mouse click can be picked as the hotkey"
        )
        self.allow_mouse_checkbox.toggled.connect(self._on_allow_mouse_changed)
        hotkeys.addWidget(self.allow_mouse_checkbox)

        self.disable_hotkeys_in_windows = True
        self.disable_hotkeys_checkbox = WrappingCheckBox("Turn Off Hotkeys While Pop-up and Additional Settings Windows Are Open", self)
        self.disable_hotkeys_checkbox.setAccessibleDescription(
            "While a pop-up window is open, hotkeys don't start a read, so typing there can't set one off. "
            "These are windows like Image Processing, the rule windows in Text Rules (Pattern, Word / Number Changes, "
            "Add with AI), Save History, Manage Add-ons, and rename and question boxes"
        )
        self.disable_hotkeys_checkbox.setChecked(self.disable_hotkeys_in_windows)
        self.disable_hotkeys_checkbox.toggled.connect(self._on_disable_hotkeys_changed)
        hotkeys.addWidget(self.disable_hotkeys_checkbox)
        # Every hotkey of the app in one list, with a Change button on each (the main window gives the list).
        self.hotkey_entries: Callable[[], list[HotkeyEntry]] | None = None
        self._hotkeys_panel = HotkeysPanel(lambda: self.hotkey_entries() if self.hotkey_entries else [], self)
        all_row = QHBoxLayout()
        self._all_hotkeys_button = QPushButton("All Hotkeys...", self)
        self._all_hotkeys_button.setAccessibleDescription("List every hotkey of the app in one place, and change them there")
        self._all_hotkeys_button.clicked.connect(self._hotkeys_panel.slide_in)
        all_row.addWidget(self._all_hotkeys_button)
        keys_button = QPushButton("No Mouse? Use These Keys", self)
        keys_button.setAccessibleDescription("The keys that work inside the window: moving between areas and tabs, and in lists")
        keys_button.clicked.connect(lambda: ShortcutsDialog(self.window()).exec())
        all_row.addWidget(keys_button)
        all_row.addStretch()
        hotkeys.addLayout(all_row)
        self._hotkeys_panel.closed.connect(self._all_hotkeys_button.setFocus)

        # -- right: Ignore Screens (under Global Hotkeys)
        ignore = self._island("Ignore Screens", right)
        self._ignore_frame = self._islands[-1][0]
        self.known_screens: list = []
        self.ignore_screens = IgnoreScreensSection(self)
        self.ignore_screens.changed.connect(self._on_ignored_screens_changed)
        self.ignore_screens.acknowledged.connect(self._on_screens_acknowledged)
        ignore.addWidget(self.ignore_screens)
        # When a screen is plugged in or taken away while the program runs.
        for signal in (QGuiApplication.instance().screenAdded, QGuiApplication.instance().screenRemoved):
            signal.connect(lambda _screen: QTimer.singleShot(300, self.recheck_screens))

        # -- bottom, full width: Updates
        updates = self._island("Updates", page)
        self._updates_frame = self._islands[-1][0]
        updates.addWidget(OfflineNote("No internet connection. Updates can't be looked for until you are online.", self))
        # An update is waiting and the page has not yet shown it by scrolling to it (see showEvent).
        self._update_to_show = False
        self._row_titles: dict[str, QLabel] = {}
        # One row for each thing: its name, what a check found (and what to do about it), and its own switch for
        # checking when the app starts. Check Now looks at all three.
        self._check_now_button = QPushButton("Check Now", self)
        self._check_now_button.setAccessibleDescription("Look for updates of the app, add-ons and voices right now")
        self._check_now_button.clicked.connect(self.check_updates_requested)
        # Just left of Check Now: the window of what the last check found, greyed out while there is nothing to show.
        self._latest_changes_button = QPushButton("Latest Changes", self)
        self._latest_changes_button.setAccessibleDescription("Show again what the last update check found: app, add-ons, voices and layouts")
        self._latest_changes_button.setEnabled(False)
        self._latest_changes_button.clicked.connect(self.latest_changes_requested)
        # Just left of Latest Changes: what changed in each version of the program (the Latest Changes window is for everything that
        # the last check found, so this one is only for GameTextReader).
        self.changelog_button = QPushButton("GameTextReader Changelog", self)
        self.changelog_button.setAccessibleDescription("What changed in each version of GameTextReader")
        self.changelog_button.clicked.connect(lambda: ChangelogDialog(self.window()).exec())
        updates.itemAt(0).layout().addWidget(self.changelog_button)
        updates.itemAt(0).layout().addWidget(self._latest_changes_button)
        updates.itemAt(0).layout().addWidget(self._check_now_button)  # In the title's row, at its right end.

        def link_button(text: str, description: str) -> QPushButton:
            button = QPushButton(text, self)
            button.setFlat(True)
            button.setCursor(Qt.CursorShape.PointingHandCursor)
            button.setStyleSheet(
                "QPushButton { color: #1a5fb4; text-decoration: underline; border: none; padding: 0 2px; background: transparent; }"
            )
            button.setAccessibleDescription(description)
            return button

        def update_row(name: str, checkbox: QCheckBox, status: QLabel, extra: QWidget | None, description: str) -> None:
            line = QFrame(self)
            line.setFrameShape(QFrame.Shape.HLine)
            line.setStyleSheet("color: #e6ecf2;")
            updates.addWidget(line)
            row = QHBoxLayout()
            row.setSpacing(12)
            title = QLabel(UPDATE_ROW_NAMES.get(name, name), self)
            title.setTextFormat(Qt.TextFormat.RichText)
            title.setStyleSheet("font-weight: bold;")
            self._row_titles[name] = title
            title.setWordWrap(True)
            title.setFixedWidth(130)
            row.addWidget(title, 0, Qt.AlignmentFlag.AlignTop)
            middle = QVBoxLayout()
            middle.setSpacing(2)
            middle.addWidget(status)  # No alignment: it takes the row's width, and a long result wraps onto more lines.
            if extra is not None:
                middle.addWidget(extra)
            row.addLayout(middle, 1)
            checkbox.setAccessibleName(f"Check for {name} updates when the app starts")
            checkbox.setAccessibleDescription(description)
            row.addWidget(checkbox, 0, Qt.AlignmentFlag.AlignTop)
            updates.addLayout(row)

        self.auto_check_app_updates = False
        self.app_update_checkbox = QCheckBox("Check at startup", self)
        self.app_update_checkbox.toggled.connect(self._on_auto_check_app_changed)
        self._app_status = self._status_label()
        about = QWidget(self)
        about_row = QHBoxLayout(about)
        about_row.setContentsMargins(0, 0, 0, 0)
        about_row.setSpacing(4)
        self._app_version_label = QLabel(f"You have Version {APP_VERSION}", self)
        self._app_version_label.setStyleSheet(SECONDARY_TEXT_STYLE)
        about_row.addWidget(self._app_version_label)
        self.download_page_button = link_button(
            "Go to Download Page on GitHub", "Open the page with the newest version of GameTextReader, in your web browser"
        )
        self.download_page_button.clicked.connect(lambda: QDesktopServices.openUrl(QUrl(RELEASES_URL)))
        about_row.addWidget(QLabel("·", self))
        about_row.addWidget(self.download_page_button)
        about_row.addStretch()
        update_row(
            "GameTextReader", self.app_update_checkbox, self._app_status, about,
            "Looks for a newer version of GameTextReader. If one is found, a window shows what is new and lets you install it.",
        )

        self.auto_check_addon_updates = False
        self.auto_check_addon_updates_checkbox = QCheckBox("Check at startup", self)
        self.auto_check_addon_updates_checkbox.toggled.connect(self._on_auto_check_addons_changed)
        self._addon_status = self._status_label()
        update_row(
            "Add-ons", self.auto_check_addon_updates_checkbox, self._addon_status, None,
            "Looks for newer versions of your add-ons, like voice, text reading and translation add-ons. Nothing is installed without asking you.",
        )

        self.auto_check_voice_updates = False
        self.auto_check_voice_updates_checkbox = QCheckBox("Check at startup", self)
        self.auto_check_voice_updates_checkbox.toggled.connect(self._on_auto_check_voices_changed)
        self._voice_status = self._status_label()
        update_row(
            "Voices", self.auto_check_voice_updates_checkbox, self._voice_status, None,
            "Looks for new voices, and for changes to the voices you have downloaded.",
        )

        self.auto_check_layout_updates = False
        self.auto_check_layout_updates_checkbox = QCheckBox("Check at startup", self)
        self.auto_check_layout_updates_checkbox.toggled.connect(self._on_auto_check_layouts_changed)
        self._layout_status = self._status_label()
        update_row(
            "Layouts", self.auto_check_layout_updates_checkbox, self._layout_status, None,
            "Looks for newer versions of the layouts you downloaded from the Layout Browser. Nothing is changed: you download the new one yourself.",
        )

        # Both columns keep their natural height, with the spare room below.
        left.addStretch()
        right.addStretch()
        page.addStretch()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._hotkeys_panel.fit_to_page()

    def _island(self, title: str, column: QVBoxLayout) -> QVBoxLayout:
        """A white rounded card with a bold title, holding one kind of setting."""
        frame, box = build_island(self, title, column)
        self._islands.append((frame, box, title))
        return box

    def _subheading(self, text: str, box: QVBoxLayout) -> None:
        """A small grey title inside an island, for a group of settings within it."""
        label = QLabel(text.upper(), self)
        label.setStyleSheet("color: #555555; font-size: 12px; font-weight: bold; background: transparent;")
        label.setContentsMargins(0, 8, 0, 0)
        label.setProperty("subheading", True)
        box.addWidget(label)

    # -- search ------------------------------------------------------------------------------------

    @staticmethod
    def _row_widgets(item) -> list[QWidget]:
        """The widgets a row of an island is made of (a row is a widget, or a layout of widgets)."""
        if item.widget() is not None:
            return [item.widget()]
        layout = item.layout()
        found = []
        for i in range(layout.count() if layout is not None else 0):
            found += SettingsPage._row_widgets(layout.itemAt(i))
        return found

    @staticmethod
    def _row_text(widgets: list[QWidget]) -> str:
        """Everything a row says, to look through: its texts, names and descriptions."""
        parts = []
        for root in widgets:
            for widget in [root, *root.findChildren(QWidget)]:
                if isinstance(widget, (QLabel, QAbstractButton)):
                    parts.append(widget.text())
                elif isinstance(widget, QComboBox):
                    parts += [widget.itemText(i) for i in range(widget.count())]
                parts += [widget.accessibleName(), widget.accessibleDescription()]
        return re.sub(r"<[^>]+>|&nbsp;|&amp;", " ", " ".join(parts)).lower()

    def _apply_search(self) -> None:
        words = self._search.text().lower().split()
        focused = QApplication.focusWidget()
        if focused is not None and focused is not self._search and self.isAncestorOf(focused):
            self._search.setFocus()  # Never leave focus on a control about to be hidden: the page would lose it.
        matches = lambda text: all(word in text for word in words)
        shown = 0
        for frame, box, title in self._islands:
            title_matches = matches(f"{title} {SEARCH_WORDS.get(title, '')}".lower())
            rows = []  # [widgets, visible, is a subheading]
            head_matches = False
            for i in range(1, box.count()):
                widgets = self._row_widgets(box.itemAt(i))
                if not widgets:
                    continue
                if widgets[0].property("subheading"):
                    head_matches = matches(self._row_text(widgets))
                    rows.append([widgets, not words or head_matches, True])
                else:
                    rows.append([widgets, not words or title_matches or head_matches or matches(self._row_text(widgets)), False])
            # A subheading stays while any row under it shows.
            for n, row in enumerate(rows):
                if row[2] and words:
                    below = []
                    for other in rows[n + 1:]:
                        if other[2]:
                            break
                        below.append(other[1])
                    row[1] = row[1] or any(below)
            for widgets, visible, _heading in rows:
                for widget in widgets:
                    widget.setVisible(visible)
            count = sum(1 for _w, visible, heading in rows if visible and not heading)
            frame.setVisible(not words or title_matches or count > 0)
            shown += count if words else 0
        self._no_results.setVisible(bool(words) and shown == 0 and not any(
            matches(f"{title} {SEARCH_WORDS.get(title, '')}".lower()) for _f, _b, title in self._islands))
        self._search_count = shown
        if words:
            self._search_announce.start()

    def _announce_search(self) -> None:
        if self._search.text().strip():
            text = f"{self._search_count} settings found" if self._search_count != 1 else "1 setting found"
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, text))

    def _column(self, columns: QHBoxLayout) -> QVBoxLayout:
        column = QVBoxLayout()
        column.setSpacing(10)
        columns.addLayout(column, 1)
        return column

    @staticmethod
    def _update_text(text: str, level: str) -> str:
        """One result of an update check as rich text: green when up to date or when there is an update (the dot after the
        name says which), red for a critical update, as it is otherwise."""
        escaped = html.escape(text)
        if level == "update" and ":" in text:
            # "Update Available:" is green; what it is about stays in the normal color.
            head, rest = escaped.split(":", 1)
            return f'<span style="{SUCCESS_TEXT_STYLE}">{head}:</span><span style="color: #000000;">{rest}</span>'
        if level in ("ok", "update"):
            return f'<span style="{SUCCESS_TEXT_STYLE}">{escaped}</span>'
        if level == "critical":
            return f'<span style="{ERROR_TEXT_STYLE} font-weight: bold;">{escaped}</span>'
        return escaped

    def _status_label(self) -> QLabel:
        """Where an update check's result shows, under the title of what it checked."""
        label = QLabel("Not checked yet", self)
        label.setTextFormat(Qt.TextFormat.RichText)
        label.setStyleSheet(SECONDARY_TEXT_STYLE)
        label.setWordWrap(True)
        return label

    def set_update_status(self, heading: str, rows: list[tuple[str, str, str]] = (), announce: bool = False,
                          checking: tuple[str, ...] | None = None) -> None:
        """What an update check found, written under the title of each thing checked. Each row is (what, words, level)
        with the level "ok", "update", "critical" or "error". With no rows, the checks are still running. (Check Now
        stays enabled: a button that gets disabled while it has focus hands focus to the sidebar, which switches page.)
        checking: with no rows, the names that are being checked now; the others keep what they showed ("Not checked yet" until
        they have been checked), since nothing is looking at them."""
        labels = {"GameTextReader": self._app_status, "Add-ons": self._addon_status, "Voices": self._voice_status, "Layouts": self._layout_status}
        found = {name: (text, level) for name, text, level in rows}
        for name, label in labels.items():
            if name in found:
                text, level = found[name]
            elif rows or (checking is not None and name not in checking):
                continue  # Not part of this check: it keeps what it showed.
            else:
                text, level = heading, ""
            label.setText(self._update_text(text, level))
            label.setAccessibleName(f"{name} update check: {text}")
            # A dot after the name when there is an update: yellow, or red when it is a critical one.
            dot = {"update": UPDATE_DOT_COLOR, "critical": "#c62828"}.get(level)
            title = self._row_titles[name]
            shown_name = UPDATE_ROW_NAMES.get(name, name)
            title.setText(f'{shown_name} <span style="color:{dot}; font-size:15px">●</span>' if dot else shown_name)
            title.setAccessibleName(f"{shown_name}, update waiting" if dot else shown_name)
        if announce and rows:
            spoken = ". ".join(f"{name}: {text}" for name, text, _level in rows)
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, spoken))
        if not announce and any(level in ("update", "critical") for _name, _text, level in rows):
            self._update_to_show = True  # (Not after Check Now: the person is on this page already.)

    def set_latest_changes_available(self, available: bool) -> None:
        """Whether the last check found something to show in the Latest Changes window (the button is greyed out when not)."""
        if not available and self._latest_changes_button.hasFocus():
            self._check_now_button.setFocus()  # A focused button that is switched off sends focus to the sidebar.
        self._latest_changes_button.setEnabled(available)

    def showEvent(self, event) -> None:
        """The first time the page is opened while an update is waiting, it opens as usual and then, a moment later,
        scrolls down to the Updates island in a short glide (not a jump), so the dot on the tab leads to what it is
        about."""
        super().showEvent(event)
        if self._update_to_show:
            self._update_to_show = False
            QTimer.singleShot(SCROLL_DELAY_MS, self._glide_to_updates)
            self.updates_seen.emit()

    def _glide_to_updates(self) -> None:
        bar = self._scroll.verticalScrollBar()
        target = min(bar.maximum(), max(0, self._updates_frame.y() + self._updates_frame.height() + 18 - self._scroll.viewport().height()))
        if target <= bar.value():
            return
        self._glide = QPropertyAnimation(bar, b"value", self)
        self._glide.setDuration(SCROLL_GLIDE_MS)
        self._glide.setStartValue(bar.value())
        self._glide.setEndValue(target)
        self._glide.setEasingCurve(QEasingCurve.Type.InOutCubic)
        self._glide.start()

    def _with_explanation(self, checkbox: QCheckBox, explanation: str, experimental: bool = False) -> QVBoxLayout:
        """The checkbox with a grey explanation under it, which screen
        readers also read along with the checkbox. experimental adds a
        bold "(Experimental)" after the checkbox's text."""
        checkbox.setAccessibleDescription(explanation)
        box = QVBoxLayout()
        box.setSpacing(2)
        if experimental:
            # A checkbox's own text can't be partly bold, so the note is a
            # separate label; clicking it ticks the checkbox like its text.
            checkbox.setAccessibleName(f"{checkbox.text()} (Experimental)")
            row = QHBoxLayout()
            row.setSpacing(4)
            row.addWidget(checkbox)
            note = QLabel("(Experimental)", self)
            note.setStyleSheet("font-weight: bold;")
            note.mousePressEvent = lambda event: checkbox.toggle()
            row.addWidget(note)
            row.addStretch()
            box.addLayout(row)
        else:
            box.addWidget(checkbox)
        label = QLabel(explanation, self)
        label.setWordWrap(True)
        label.setStyleSheet(SECONDARY_TEXT_STYLE)
        label.setContentsMargins(EXPLANATION_INDENT, 0, 0, 0)
        box.addWidget(label)
        return box

    def _build_volume_row(self) -> QHBoxLayout:
        row = QHBoxLayout()
        row.addWidget(QLabel("GameTextReader Volume:", self))
        self._volume_slider = StepSlider(0, 100, 5, 10, self, "%", "GameTextReader Volume")
        self._volume_slider.setMaximumWidth(220)
        self._volume_slider.set_value(DEFAULT_VOLUME)
        self._volume_slider.value_changed.connect(self._on_volume_changed)
        row.addWidget(self._volume_slider)
        row.addStretch()
        return row

    def _on_volume_changed(self, value: int) -> None:
        if self.tts_service is not None:
            try:
                self.tts_service.set_volume(value)
            except RuntimeError:
                pass  # No TTS engine on this platform - nothing to set yet.
        self._emit_changed()

    def set_volume(self, value: int) -> None:
        self._volume_slider.set_value(value)

    def volume(self) -> int:
        return self._volume_slider.value()

    # -- OCR: kept by self.ocr, shown on the Add-ons page ---------------------------------------

    @property
    def ocr_engine(self) -> str | None:
        """The OCR engine in use for every area."""
        return self.ocr.engine

    def refresh_ocr_engines(self) -> None:
        """The OCR engines there are now (one was installed, removed or set up)."""
        self.ocr.refresh_engines()

    def ocr_language(self) -> str | None:
        return self.ocr.language()

    def ocr_language_for(self, engine: str | None) -> str | None:
        return self.ocr.language_for(engine)

    def engine_for_area(self, area_engine: str) -> str | None:
        return self.ocr.engine_for_area(area_engine)

    def ocr_min_confidence(self) -> int | None:
        return self.ocr.min_confidence()

    def ocr_min_confidence_for(self, engine: str | None) -> int | None:
        return self.ocr.min_confidence_for(engine)

    def _add_action_hotkey_row(
        self, layout: QVBoxLayout, name: str, description: str, label: str | None = None
    ) -> ActionHotkey:
        action = ActionHotkey(self.hotkey_service, lambda: name, self, description)
        action.changed.connect(self._emit_changed)
        row = QHBoxLayout()
        name_label = QLabel(f"{label or name}:", self)
        name_label.setMinimumWidth(HOTKEY_LABEL_WIDTH)
        row.addWidget(name_label)
        row.addWidget(action.button)
        row.addStretch()
        layout.addLayout(row)
        return action

    def _on_announce_no_text_changed(self, checked: bool) -> None:
        self.announce_no_text = checked
        self.no_text_message_edit.setEnabled(checked)
        self._emit_changed()

    def _on_close_editor_changed(self, checked: bool) -> None:
        self.close_editor_on_outside_click = checked
        self._emit_changed()

    def _on_monitoring_notice_changed(self, checked: bool) -> None:
        self.monitoring_notice = checked
        self._emit_changed()

    def _on_always_translate_changed(self, checked: bool) -> None:
        self.always_translate = checked
        self._emit_changed()

    def _on_no_text_message_changed(self) -> None:
        self.no_text_message = self.no_text_message_edit.text().strip() or DEFAULT_NO_TEXT_MESSAGE
        self.no_text_message_edit.setText(self.no_text_message)
        self._emit_changed()

    def _on_master_triggered(self) -> None:
        """The master hotkey was pressed: every other hotkey turns off, or on again."""
        self.hotkeys_on = not self.hotkeys_on
        self.hotkey_service.master_off = not self.hotkeys_on
        logging.info("Hotkeys turned %s by the master hotkey", "on" if self.hotkeys_on else "off")
        text = "Hotkeys On" if self.hotkeys_on else "Hotkeys Off"
        if self.master_sound:
            sound = "hotkey_on.wav" if self.hotkeys_on else "hotkey_off.wav"
            sound_service.play_file(os.path.join(APP_DIR, "assets", sound), self.master_sound_volume)
        if self.master_banner:
            self._banner.show_message(text, "#7CFC9A" if self.hotkeys_on else "#FF8A80")
        QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, text))

    def place_detection_settings(self, widget: QWidget) -> None:
        """Shows the settings for picking a detection area (their hotkey, Freeze Screen, minimize) in Areas and Capture, under
        When Picking a Detection Area."""
        self._detection_slot.addWidget(widget)

    def show_problem_notice(self, text: str) -> None:
        """A red banner (and the words for a screen reader) for something that went wrong while reading. Shown whatever the
        Master Hotkey notice choices are: it says why nothing was read."""
        self._banner.show_message(text, "#FF8A80")
        QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, text))

    def show_status_notice(self, text: str, good: bool) -> None:
        """A banner and a sound, like the hotkeys on/off notice (and following the same two choices), for something
        that started or stopped by itself (monitoring)."""
        if not self.monitoring_notice:
            return
        if self.master_sound:
            sound = "hotkey_on.wav" if good else "hotkey_off.wav"
            sound_service.play_file(os.path.join(APP_DIR, "assets", sound), self.master_sound_volume)
        if self.master_banner:
            self._banner.show_message(text, "#7CFC9A" if good else "#FF8A80")

    def _on_master_hotkey_changed(self) -> None:
        self.hotkey_service.master_hotkey = self.master_hotkey.hotkey

    def _on_master_options_changed(self) -> None:
        self.master_sound = self.master_sound_checkbox.isChecked()
        self.master_sound_volume = self.master_sound_slider.value()
        self.master_sound_slider.setEnabled(self.master_sound)
        self.master_banner = self.master_banner_checkbox.isChecked()
        self._emit_changed()

    def mark_hotkey_tip_seen(self) -> None:
        """The tip about hotkeys for reading the selected text was shown: it is not shown again."""
        self.hotkey_tip_seen = True
        self._emit_changed()

    def turn_off_usage_reminder(self) -> None:
        """The reminder's own "Don't show this again" was ticked: it is off now, without asking again (the reminder just said why
        it matters). It can be turned on again here."""
        self.usage_reminder_checkbox.blockSignals(True)
        self.usage_reminder_checkbox.setChecked(False)
        self.usage_reminder_checkbox.blockSignals(False)
        self.usage_reminder = False
        self._emit_changed()

    def _on_usage_reminder_toggled(self, checked: bool) -> None:
        if not checked and not self._applying:
            answer = QMessageBox.warning(
                self,
                "Turn Off the Online Services Reminder?",
                "Online services can bill you for what goes over their free amount, and some do not warn you first.\n\n"
                "Without this reminder you have to remember to check your usage on their websites yourself.\n\n"
                "Turn the reminder off?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if answer != QMessageBox.StandardButton.Yes:
                self.usage_reminder_checkbox.blockSignals(True)
                self.usage_reminder_checkbox.setChecked(True)
                self.usage_reminder_checkbox.blockSignals(False)
                return
        self.usage_reminder = checked
        if not self._applying:
            self._emit_changed()

    def _on_support_reminder_toggled(self, checked: bool) -> None:
        self.support_reminder = checked
        if not self._applying:
            self._emit_changed()

    def _on_send_counters_toggled(self, checked: bool) -> None:
        self.send_counters = checked
        download_counter.set_enabled(checked)
        if not self._applying:
            self._emit_changed()

    def _on_brightness_changed(self, value: int) -> None:
        self.notice_brightness = value
        banner_module.set_brightness(value)
        if not self._applying:
            self._preview_banner.show_text("Notification preview", "#ffffff")
            # Put away shortly after the last change (keyboard or click); a drag hides it on release instead.
            if not self.brightness_slider.slider().isSliderDown():
                self._preview_timer.start()
            else:
                self._preview_timer.stop()
            self._emit_changed()

    def _on_edit_placement(self) -> None:
        if self.notice_position:
            x, y = self.notice_position
        else:
            screen = self.screen().availableGeometry()
            x, y = screen.center().x(), screen.top() + 40
        self._placement.start(x, y)

    def _on_notice_placed(self, x: int, y: int) -> None:
        self.notice_position = [x, y]
        banner_module.set_position((x, y))
        self.reset_placement_button.setEnabled(True)
        self.edit_placement_button.setFocus()
        self._emit_changed()

    def _on_reset_placement(self) -> None:
        self.notice_position = []
        banner_module.set_position(None)
        self.reset_placement_button.setEnabled(False)
        self.edit_placement_button.setFocus()
        self._emit_changed()

    def _on_status_on_screen_changed(self) -> None:
        self.status_on_screen = self.status_on_screen_checkbox.isChecked()
        self._emit_changed()

    def _on_sidebar_changed(self) -> None:
        self.sidebar_icons = self.sidebar_icons_checkbox.isChecked()
        self.sidebar_icon_side = self._sidebar_side_combo.currentData()
        self._sidebar_side_combo.setEnabled(self.sidebar_icons)
        self._emit_changed()

    def _on_controller_style_changed(self) -> None:
        self.controller_style = self._controller_style_combo.currentData()
        gamepad_service.service.style_setting = self.controller_style
        refresh_hotkey_buttons()
        self._emit_changed()

    def _on_key_names_changed(self, _index: int) -> None:
        self.key_names_keyboard = self._key_names_combo.currentData()
        hotkey_layout.set_display_keyboard(self.key_names_keyboard)
        refresh_hotkey_buttons()
        self._emit_changed()

    def _on_allow_mouse_changed(self, checked: bool) -> None:
        if checked and not self._applying:
            master = self.master_hotkey.hotkey if self.master_hotkey is not None else None
            if master is None:
                # A left click as a hotkey would trigger all the time, with no way to turn hotkeys off.
                self.allow_mouse_checkbox.blockSignals(True)
                self.allow_mouse_checkbox.setChecked(False)
                self.allow_mouse_checkbox.blockSignals(False)
                QMessageBox.warning(
                    self,
                    "Set the Master Hotkey First",
                    "With the left or right mouse button as a hotkey, the program can't be used without a way to turn "
                    "the hotkeys off.\n\nSet the Master Hotkey first (Global Hotkeys, above), then turn this on.",
                )
                return
            QMessageBox.information(
                self,
                "Left and Right Mouse Buttons",
                f"Remember: you can use the Master Hotkey ({format_hotkey(master)}) to turn off all hotkeys, "
                "so a click no longer triggers a read.",
            )
        self.allow_mouse_left_right = checked
        self._emit_changed()

    def _on_disable_hotkeys_changed(self, checked: bool) -> None:
        self.disable_hotkeys_in_windows = checked
        self._emit_changed()

    def _on_fullscreen_mode_changed(self, checked: bool) -> None:
        self.fullscreen_mode = checked
        self._emit_changed()

    def _on_auto_check_app_changed(self, checked: bool) -> None:
        self.auto_check_app_updates = checked
        self._emit_changed()

    def _on_auto_check_addons_changed(self, checked: bool) -> None:
        self.auto_check_addon_updates = checked
        self._emit_changed()

    def _on_auto_check_layouts_changed(self, checked: bool) -> None:
        self.auto_check_layout_updates = checked
        self._emit_changed()

    def _on_auto_check_voices_changed(self, checked: bool) -> None:
        self.auto_check_voice_updates = checked
        self._emit_changed()

    def apply_settings(self, settings: AppSettings) -> None:
        """Show saved settings (e.g. at startup) without reporting them as
        a user change."""
        self._applying = True
        try:
            self.set_volume(settings.volume)
            if self.stop_hotkey is not None:
                self.stop_hotkey.set_hotkey(settings.stop_hotkey)
                self.pause_hotkey.set_hotkey(settings.pause_hotkey)
                self.edit_area_hotkey.set_hotkey(settings.edit_area_hotkey)
                self.master_hotkey.set_hotkey(settings.master_hotkey)
                self._on_master_hotkey_changed()
                self.master_sound_checkbox.setChecked(settings.master_sound)
                self.master_sound_slider.set_value(settings.master_sound_volume)
                self.master_banner_checkbox.setChecked(settings.master_banner)
                self._on_master_options_changed()
            self.announce_no_text_checkbox.setChecked(settings.announce_no_text)
            self.no_text_message_edit.setText(settings.no_text_message or DEFAULT_NO_TEXT_MESSAGE)
            self._on_no_text_message_changed()
            self.always_translate_checkbox.setChecked(settings.always_translate)
            self.monitoring_notice_checkbox.setChecked(settings.monitoring_notice)
            self.close_editor_checkbox.setChecked(settings.close_editor_on_outside_click)
            self.status_on_screen_checkbox.setChecked(settings.status_on_screen)
            self._on_status_on_screen_changed()
            self.notice_position = list(settings.notice_position)[:2] if len(settings.notice_position) >= 2 else []
            banner_module.set_position(tuple(self.notice_position) if self.notice_position else None)
            self.reset_placement_button.setEnabled(bool(self.notice_position))
            self.brightness_slider.set_value(settings.notice_brightness)
            self.usage_reminder_checkbox.setChecked(settings.usage_reminder)
            self.support_reminder_checkbox.setChecked(settings.support_reminder)
            self.send_counters_checkbox.setChecked(settings.send_counters)
            self.hotkey_tip_seen = settings.hotkey_tip_seen
            self.sidebar_icons_checkbox.setChecked(settings.sidebar_icons)
            self._sidebar_side_combo.setCurrentIndex(max(self._sidebar_side_combo.findData(settings.sidebar_icon_side), 0))
            self._on_sidebar_changed()
            self._controller_style_combo.setCurrentIndex(max(self._controller_style_combo.findData(settings.controller_style), 0))
            self.allow_mouse_checkbox.setChecked(settings.allow_mouse_left_right)
            index = max(self._key_names_combo.findData(settings.key_names_keyboard), 0)
            self._key_names_combo.setCurrentIndex(index)  # A keyboard that is not installed any more: follow Windows.
            self.disable_hotkeys_checkbox.setChecked(settings.disable_hotkeys_in_windows)
            self.fullscreen_mode_checkbox.setChecked(settings.fullscreen_mode)
            self.app_update_checkbox.setChecked(settings.auto_check_app_updates)
            self.auto_check_addon_updates_checkbox.setChecked(settings.auto_check_addon_updates)
            self.auto_check_voice_updates_checkbox.setChecked(settings.auto_check_voice_updates)
            self.auto_check_layout_updates_checkbox.setChecked(settings.auto_check_layout_updates)
            self.ocr.apply(settings)
            screens.set_ignored(list(settings.ignored_screens))
            self.ignore_screens.set_ignored(list(settings.ignored_screens))
            self.known_screens = list(settings.known_screens)
            self.recheck_screens()
        finally:
            self._applying = False

    def fill_settings(self, settings: AppSettings) -> None:
        """Copy this page's current values into settings."""
        settings.volume = self.volume()
        if self.stop_hotkey is not None:
            settings.stop_hotkey = self.stop_hotkey.hotkey
            settings.pause_hotkey = self.pause_hotkey.hotkey
            settings.edit_area_hotkey = self.edit_area_hotkey.hotkey
            settings.master_hotkey = self.master_hotkey.hotkey
            settings.master_sound = self.master_sound
            settings.master_sound_volume = self.master_sound_volume
            settings.master_banner = self.master_banner
        self.ocr.fill(settings)
        settings.announce_no_text = self.announce_no_text
        settings.no_text_message = self.no_text_message
        settings.always_translate = self.always_translate
        settings.monitoring_notice = self.monitoring_notice
        settings.close_editor_on_outside_click = self.close_editor_on_outside_click
        settings.status_on_screen = self.status_on_screen
        settings.notice_position = list(self.notice_position)
        settings.notice_brightness = self.notice_brightness
        settings.usage_reminder = self.usage_reminder
        settings.support_reminder = self.support_reminder
        settings.send_counters = self.send_counters
        settings.hotkey_tip_seen = self.hotkey_tip_seen
        settings.sidebar_icons = self.sidebar_icons
        settings.sidebar_icon_side = self.sidebar_icon_side
        settings.controller_style = self.controller_style
        settings.key_names_keyboard = self.key_names_keyboard
        settings.allow_mouse_left_right = self.allow_mouse_left_right
        settings.disable_hotkeys_in_windows = self.disable_hotkeys_in_windows
        settings.fullscreen_mode = self.fullscreen_mode
        settings.ignored_screens = self.ignore_screens.ignored()
        settings.known_screens = list(self.known_screens)
        settings.auto_check_app_updates = self.auto_check_app_updates
        settings.auto_check_addon_updates = self.auto_check_addon_updates
        settings.auto_check_voice_updates = self.auto_check_voice_updates
        settings.auto_check_layout_updates = self.auto_check_layout_updates

    def recheck_screens(self) -> None:
        """Compares the screens with the ones that were known: when they differ, Ignore Screens turns yellow and says how. With none known
        yet (the first time), the ones there are now are taken as known."""
        now = screens.snapshot()
        if not self.known_screens:
            self.known_screens = now
        words = screens.describe_change(self.known_screens, now)
        self.ignore_screens.refresh()
        self.ignore_screens.show_change(words)
        self._ignore_frame.setStyleSheet(
            f"#{island.OBJECT_NAME} {{ border: 2px solid #e0b400; border-radius: 8px; background-color: #fff8e1; }}" if words else island.STYLE
        )
        self.screens_changed.emit(bool(words))

    def _on_screens_acknowledged(self) -> None:
        self.known_screens = screens.snapshot()
        self.recheck_screens()
        self._emit_changed()

    def _on_ignored_screens_changed(self, ids: list) -> None:
        screens.set_ignored(ids)
        self._emit_changed()

    def _emit_changed(self) -> None:
        if not self._applying:
            self.changed.emit()

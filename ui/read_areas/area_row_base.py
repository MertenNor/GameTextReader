"""Shared plumbing for a single area row's controls (name, hotkey, voice,
Settings button) - the pieces that behave identically for every area type:
hotkey capture, voice list population, and running the actual
capture-then-OCR-then-speak pipeline once triggered. What a trigger actually
does differs per type (see _perform_hotkey_action), and each type
(AutoReadAreaRow, ReadAreaRow) supplies that plus its own extra settings on
top of this.
"""
import logging
import threading
from collections.abc import Callable

import shiboken6

from PIL import Image
from PySide6.QtCore import QObject, QRect, Qt, QTimer, Signal
from PySide6.QtWidgets import QApplication, QCheckBox, QLabel, QLineEdit, QMessageBox, QPushButton, QSpinBox, QWidget

from services.automation import selected_text_service
from services.ocr import ocr_service
from services.system import connectivity
from services.translation import translation_service
from services.speech import tts_service as tts_service_module
from services.hotkeys.hotkey_service import HotkeyService, without
from services.ocr.image_processing_service import ImageProcessingSettings
from services.system.background_runner import BackgroundRunner
from services.automation.read_service import ReadOptions, ReadResult, process_text, recognize, speak_result
from services.automation.screen_capture_service import capture_region
from services.automation.text_filter_service import FilteredText, TextFilters, apply_filters
from services.automation.text_replacement_service import ReplacedText, TextReplacements
from services.speech.tts_service import SPEED_DEFAULT, SPEED_MAX, SPEED_MIN, TtsService
from ui.widgets.clipboard_copy import ClipboardCopy
from ui.read_areas.box_color_dialog import random_box_color
from ui.hotkeys.hotkey_button import HotkeyButton
from ui.hotkeys.hotkey_capture import HotkeyCapture
from ui.main_thread import run_on_main_thread
from ui.addons.no_ocr_notice import no_ocr_notice
from ui.settings.settings_page import SettingsPage
from ui.voices.voice_columns import SPEED_LIMIT_NOTE, VoiceComboBox, has_speed_limit

NO_VOICE_LABEL = "No TTS engine available"
# What an area's hotkey button says while the area has no hotkey.
ROW_HOTKEY_LABEL = "Click to set hotkey"

# One worker shared by every area, so reads run one at a time, in order.
_reader = BackgroundRunner()

# Shown for a moment when the row's hotkey fires: the row's text turns bold.
CELL_STYLE_TRIGGERED = "font-weight: bold;"


# How long a read that has text waits for its voice to begin (a voice may take a while to be made) before the tile goes back to normal.
VOICE_WAIT_SECONDS = 10


# The online services' answers that already got a window (see _say_service_error).
_shown_service_errors: set[str] = set()

class AreaRowBase(QObject):
    """Not a widget itself: the controls are placed directly into cells of
    the read areas table (see ReadAreasPage) so arrow keys can move between
    them like a grid."""

    settings_requested = Signal(object)
    # (row, ReadResult) after every completed read, empty text included.
    read_finished = Signal(object, object)
    active_changed = Signal(bool)  # The area started reading (shown on its tile as pressed), or is all done (back to normal).
    # This area's hotkey was set, changed or removed.
    hotkey_changed = Signal()
    _hotkey_triggered = Signal()

    def __init__(
        self,
        name: str,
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
        # Set by remove(), so a read still running in the background when
        # the row is removed is dropped instead of spoken.
        self._removed = False
        # The style of each field while the row flashes after its hotkey was pressed.
        self._styles_before_flash: dict[QWidget, str] = {}
        # Called once the read in progress is over (see read_for_automation).
        self._read_done_callbacks: list[Callable[[], None]] = []
        # While a read is going on, and its speech: the tile looks pressed (see _begin_activity).
        self.active = False
        self._spoke = False
        self._voice_seen = False
        self._quiet_looks = 0
        self._activity_timer = QTimer(self)
        self._activity_timer.setInterval(150)
        self._activity_timer.timeout.connect(self._check_activity)
        self.region: QRect | None = None
        self.hotkey: str | None = None
        self.queue_next_scan = False
        # Translation: on for this area, and its own languages ("" uses the translation settings in Add-ons).
        self.translate_from = ""
        self.translate_to = ""
        self.translate_hint = ""
        # The OCR engine this area reads with: "" for the one chosen in Settings.
        self.ocr_engine = ""
        self.preprocess_enabled = False
        self.processing_settings = ImageProcessingSettings()
        # Picked once here, then saved with the layout, so a Read Area's
        # box keeps the same color in the editor every time.
        self.box_color = random_box_color()

        # Every cell widget gets `parent` (the real QWidget page that owns
        # this row, e.g. ReadAreasPage) as its Qt parent from the moment
        # it's constructed, rather than being created parentless, so its
        # lifetime never hangs on Python reference counting alone before
        # setCellWidget() reparents it into the table. Note these widgets
        # must never be detached with QTableWidget.removeCellWidget() and
        # reattached: that call schedules the widget for deletion.
        self.name_edit = QLineEdit(name, parent)
        self.name_edit.setAccessibleName("Area name")

        self.hotkey_button = HotkeyButton(ROW_HOTKEY_LABEL, parent)
        self._hotkey_capture = HotkeyCapture(
            hotkey_service,
            self.hotkey_button,
            name=lambda: self.name_edit.text(),
            current_hotkey=lambda: self.hotkey,
            on_new_hotkey=self._set_hotkey,
            parent=self,
            on_clear_hotkey=self._clear_hotkey,
        )

        self.voice_combo = VoiceComboBox(parent)
        self.voice_combo.setAccessibleName("Voice")
        # The table's Voice column is narrow, so the closed box elides long
        # voice names - a tooltip shows the full name on hover, and the
        # dropdown popup itself is widened to fit the longest one so it's
        # readable once opened (NVDA reads the real, un-elided text either
        # way, so this is purely for sighted users).
        self.voice_combo.currentTextChanged.connect(self.voice_combo.setToolTip)
        self.voice_combo.currentIndexChanged.connect(self._update_speed_hint)
        self._missing_voice: str | None = None  # A voice the layout names that is not on this computer: kept, so saving does not lose it.
        self.voice_combo.currentIndexChanged.connect(lambda _index: self.forget_missing_voice())
        self.voice_combo.currentIndexChanged.connect(self._prepare_voice)
        self.refresh_voices()

        # Read speed as a percent of the voice's normal speed (100 = normal).
        # The grey line under the name in the list: which voice the area reads with.
        self.sub_label = QLabel(parent)
        self.sub_label.setStyleSheet("color: #555555; font-size: 12px; border: none; background: transparent;")
        self.sub_label.setAccessibleName("")
        self.voice_combo.currentTextChanged.connect(self._update_sub_label)
        self._update_sub_label()

        self.speed_spinbox = QSpinBox(parent)
        self.speed_spinbox.setRange(SPEED_MIN, SPEED_MAX)
        self.speed_spinbox.setSingleStep(10)
        self.speed_spinbox.setValue(SPEED_DEFAULT)
        self.speed_spinbox.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._update_speed_hint()

        self.settings_button = QPushButton("Settings", parent)
        self.settings_button.clicked.connect(lambda: self.settings_requested.emit(self))

        # Whether this area translates what it reads. Its column only shows while translation is enabled.
        self.translate_checkbox = QCheckBox(parent)

        # Whether everything copied is read with this area's voice and speed (set in the area's Settings). Only one
        # area can have it.
        self.read_clipboard = False
        # Which group of the Read Areas list it is in (set by the page that lists it).
        self.group = 0

        # Only shown while picking areas to delete (see ReadAreasPage).
        self.delete_checkbox = QCheckBox(parent)

        self.cell_widgets = (
            self.name_edit,
            self.hotkey_button,
            self.voice_combo,
            self.speed_spinbox,
            self.translate_checkbox,
            self.settings_button,
            self.delete_checkbox,
        )
        logging.info("AreaRowBase: __init__ nearly done (cell_widgets assembled)")

        self.name_edit.textChanged.connect(self.update_accessible_names)
        self.update_accessible_names(name)

        self._hotkey_triggered.connect(self._on_hotkey_triggered)

    def _update_sub_label(self, *_args) -> None:
        text = self.voice_combo.currentText() if self.voice_combo.isEnabled() else ""
        self.sub_label.setText(text)

    def update_accessible_names(self, name: str) -> None:
        self.hotkey_button.setAccessibleName(f"Hotkey for {name}")
        self.hotkey_button.setAccessibleDescription(self._hotkey_accessible_description())
        self.speed_spinbox.setAccessibleName(f"Read speed for {name}")
        self.translate_checkbox.setAccessibleName(f"Translate {name}")
        self.translate_checkbox.setAccessibleDescription("Translate what this area reads before it is spoken")
        self.settings_button.setAccessibleName(f"Settings for {name}")
        self.delete_checkbox.setAccessibleName(f"Delete {name}")

    @property
    def translate(self) -> bool:
        """Whether this area translates what it reads (when translation is enabled)."""
        return self.translate_checkbox.isChecked()

    @property
    def translates(self) -> bool:
        """Whether a read of this area is translated: its own box is ticked, or Always Translate is on."""
        return self.translate or self.settings_page.always_translate

    @translate.setter
    def translate(self, value: bool) -> None:
        self.translate_checkbox.setChecked(value)

    @property
    def speed(self) -> int:
        """Read speed in percent (100 = normal), shown in this row's own box."""
        return self.speed_spinbox.value()

    @speed.setter
    def speed(self, value: int) -> None:
        self.speed_spinbox.setValue(value)

    def _hotkey_accessible_description(self) -> str:
        raise NotImplementedError

    def _perform_hotkey_action(self) -> None:
        """What this row's hotkey actually does, after the triggered-style
        flash. Differs per area type (reselect-then-read vs. just read)."""
        raise NotImplementedError

    def remove(self) -> None:
        self._removed = True
        if self.hotkey is not None:
            self.hotkey_service.unregister(self.hotkey)
        # The cell widgets are cleaned up by QTableWidget.removeRow(); this QObject
        # itself is parented to ReadAreasPage, not to them, so it needs its own
        # deleteLater() or it outlives the row it belonged to.
        self.deleteLater()

    def apply_saved_hotkey(self, hotkey: str) -> bool:
        """Registers a hotkey loaded from a saved layout, same end state as
        a real capture (_set_hotkey) but without the capture dialog.
        Returns False (and leaves this row with no hotkey) if the saved
        string doesn't register - e.g. a legacy hotkey spelling this app's
        HotkeyService doesn't recognize."""
        if not self.hotkey_service.register(
            hotkey, lambda: self._hotkey_triggered.emit(), self.name_edit.text, self._on_hotkey_taken
        ):
            return False

        self.hotkey = hotkey
        self.hotkey_button.set_hotkey(hotkey, ROW_HOTKEY_LABEL)
        self.update_accessible_names(self.name_edit.text())
        return True

    def refresh_voices(self) -> None:
        """Fill the voice dropdown with My Voices, keeping the chosen voice if it's
        still there."""
        chosen = self.voice_combo.currentData()
        self.voice_combo.blockSignals(True)
        if tts_service_module.AVAILABLE_ENGINES:
            self.voice_combo.fill(self.tts_service.list_numbered_voices())
            self.voice_combo.setEnabled(True)
        else:
            self.voice_combo.clear()
            self.voice_combo.addItem(NO_VOICE_LABEL)
            self.voice_combo.setEnabled(False)
        index = self.voice_combo.findData(chosen) if chosen else -1
        if self._missing_voice:
            # The voice the layout names may be here now (it was downloaded): then it is the one shown.
            found = self.voice_combo.findData(self._missing_voice)
            if found >= 0:
                index, self._missing_voice = found, None
        self.voice_combo.setCurrentIndex(max(index, 0) if self.voice_combo.count() else -1)
        self.voice_combo.blockSignals(False)
        self.voice_combo.setToolTip(self.voice_combo.currentText())
        self._update_speed_hint()
        # A little after the window is up, so it never slows the start.
        QTimer.singleShot(1500, self._prepare_voice)

    def _update_speed_hint(self) -> None:
        """Read speed's description (and tooltip), with a note for a voice that stops
        getting faster at some point."""
        speed = getattr(self, "speed_spinbox", None)
        if speed is None:
            return  # The row is still being built.
        description = "Percent of normal speed, 100 is normal"
        if has_speed_limit(self.voice_combo.currentData()):
            description += f". {SPEED_LIMIT_NOTE}"
            speed.setToolTip(SPEED_LIMIT_NOTE)
        else:
            speed.setToolTip("")
        speed.setAccessibleDescription(description)

    def _prepare_voice(self) -> None:
        """Gets the chosen voice ready in the background, so the first read isn't slow."""
        if self.tts_service is not None:
            self.tts_service.prepare_voice(self.voice_combo.currentData())

    def apply_saved_voice(self, voice: str | None) -> None:
        if voice is None:
            return
        index = self.voice_combo.findData(voice)
        if index >= 0:
            self.voice_combo.setCurrentIndex(index)
            self._missing_voice = None
        else:
            self._missing_voice = voice  # Not on this computer: the list shows another voice, but the name stays in the layout.

    def forget_missing_voice(self) -> None:
        """The person picked a voice: the one the layout named that was missing is not kept any more."""
        self._missing_voice = None

    def chosen_voice(self) -> str | None:
        """The voice this area is saved with: the one the layout named when it is not here, else what the list shows."""
        if self._missing_voice:
            return self._missing_voice
        return self.voice_combo.currentData() if self.voice_combo.isEnabled() else None

    @property
    def hotkey_capture(self) -> HotkeyCapture:
        return self._hotkey_capture

    def start_hotkey_capture(self, dialog_parent: QWidget | None = None) -> None:
        """Capture a new hotkey from somewhere other than this row's own
        hotkey button - e.g. the Read Areas editor's options panel, which
        passes itself as dialog_parent so the capture dialog opens above
        that topmost window instead of behind it."""
        self._hotkey_capture.start(dialog_parent)

    def set_hotkey_value(self, hotkey: str | None) -> None:
        """Sets the hotkey (None takes it away) from outside the capture window, like Undo in the All Hotkeys panel."""
        if hotkey:
            self._set_hotkey(hotkey)
        else:
            self._clear_hotkey()
        self.hotkey_button.set_hotkey(self.hotkey, ROW_HOTKEY_LABEL)

    def _set_hotkey(self, hotkey: str) -> None:
        if self.hotkey is not None:
            self.hotkey_service.unregister(self.hotkey)
        self.hotkey = hotkey
        self.hotkey_service.register(
            hotkey, lambda: self._hotkey_triggered.emit(), self.name_edit.text, self._on_hotkey_taken
        )
        self.hotkey_button.setAccessibleDescription(self._hotkey_accessible_description())
        self.hotkey_changed.emit()

    def _on_hotkey_taken(self, taken: str) -> None:
        """The user gave one of this area's hotkeys to something else: the others stay."""
        remaining = without(self.hotkey, taken)
        if remaining:
            self._set_hotkey(remaining)
        else:
            self._clear_hotkey()
        self.hotkey_button.set_hotkey(self.hotkey, ROW_HOTKEY_LABEL)

    def _clear_hotkey(self) -> None:
        if self.hotkey is not None:
            self.hotkey_service.unregister(self.hotkey)
        self.hotkey = None
        self.hotkey_button.setAccessibleDescription(self._hotkey_accessible_description())
        self.hotkey_changed.emit()

    def _on_hotkey_triggered(self) -> None:
        # Each field keeps its own style (the tile's name has none of a text box's look) and gets bold on top.
        if not self._styles_before_flash:
            self._styles_before_flash = {widget: widget.styleSheet() for widget in self.cell_widgets}
            for widget, style in self._styles_before_flash.items():
                widget.setStyleSheet(f"{style} * {{ {CELL_STYLE_TRIGGERED} }}")
        QTimer.singleShot(300, self._clear_triggered_style)
        self._perform_hotkey_action()

    def _clear_triggered_style(self) -> None:
        for widget, style in self._styles_before_flash.items():
            widget.setStyleSheet(style)
        self._styles_before_flash = {}

    def _read_area(self) -> None:
        self._read()

    def read_from_image(self, image: Image.Image) -> None:
        """Read this area from an image the caller already captured (e.g.
        the Read Areas editor, whose own overlay would otherwise end up in
        a fresh screenshot), with this row's usual settings."""
        self._read(image)

    def read_options(self, trial: bool = False) -> ReadOptions:
        """This row's current read settings, as one bundle. trial: a test
        read (e.g. from the Image Processing window) that shouldn't count
        as read for "Ignore text already read"."""
        filter_text = None
        if self.text_filters is not None:
            filter_text = self._trial_filter_text if trial else self._filter_text
        languages = translation_service.choose(self.translates, self.translate_from, self.translate_to)
        engine = self.settings_page.engine_for_area(self.ocr_engine)
        return ReadOptions(
            ocr_engine=engine,
            ocr_language=self.settings_page.ocr_language_for(engine),
            ocr_min_confidence=self.settings_page.ocr_min_confidence_for(engine),
            preprocess=self.processing_settings if self.preprocess_enabled else None,
            voice_name=self.voice_combo.currentData() if self.voice_combo.isEnabled() else None,
            speed=self.speed,
            wait_for_current_speech=self.queue_next_scan,
            announce_empty=self.settings_page.announce_no_text,
            empty_message=self.settings_page.no_text_message,
            filter_text=filter_text,
            source=self.name_edit.text(),
            replace_text=self._replace_text if self.text_replacements is not None else None,
            translate_text=(lambda text: translation_service.translate(text, *languages, self.translate_hint)) if languages else None,
            replace_translated=self._replace_translated_text if self.text_replacements is not None else None,
            translation_label=(
                f"{translation_service.language_name(languages[0])} to {translation_service.language_name(languages[1])}"
                if languages
                else ""
            ),
        )

    def _filter_text(self, text: str) -> FilteredText:
        # This row's own id, so text already read is remembered per area.
        # Runs on the background read thread.
        return self.text_filters.apply(text, area=id(self))

    def _trial_filter_text(self, text: str) -> FilteredText:
        return apply_filters(text, self.text_filters.settings)

    def _replace_text(self, text: str) -> ReplacedText:
        # This row's own id, so Changes rules compare each area only with
        # its own last scan. Runs on the background read thread.
        return self.text_replacements.apply(text, area=id(self))

    def _replace_translated_text(self, text: str) -> ReplacedText:
        # Its own key, so Changes rules keep the last translated text apart from the last
        # text as it was read. Runs on the background read thread.
        return self.text_replacements.apply(text, area=(id(self), "translated"))

    # False for an area whose spot is picked again at every read (it has no fixed spot to capture ahead of time).
    can_capture_ahead = True

    def capture_for_automation(self) -> Image.Image | None:
        """The picture of this area's spot right now, to be read later by read_for_automation(image=...). None when
        there is nothing to capture ahead (it reads text, has no spot, or its spot is picked at every read): it is
        then captured at its own turn."""
        if (
            not self.can_capture_ahead
            or self.read_clipboard
            or self.ocr_engine == selected_text_service.SELECTED_TEXT
            or self.region is None
        ):
            return None
        try:
            return capture_region(
                (
                    self.region.x(),
                    self.region.y(),
                    self.region.x() + self.region.width(),
                    self.region.y() + self.region.height(),
                ),
                fullscreen_mode=self.settings_page.fullscreen_mode,
            )
        except Exception as error:
            logging.error("Couldn't capture '%s' ahead of its turn: %s", self.name_edit.text(), error)
            return None

    def read_for_automation(self, on_done: Callable[[], None], image: Image.Image | None = None) -> None:
        """Read this area like its hotkey does, for an automation (e.g. an
        Area Combo step). on_done is called once the read is over: spoken,
        nothing found, failed, or not possible at all. image: a picture
        already captured with capture_for_automation, read instead of
        capturing now."""
        self._read_done_callbacks.append(on_done)
        if image is not None:
            self._read(image)
        else:
            self._perform_hotkey_action()

    def _finish_read(self) -> None:
        callbacks, self._read_done_callbacks = self._read_done_callbacks, []
        for callback in callbacks:
            callback()
        if self._spoke and self.tts_service is not None:
            self._activity_timer.start()  # Pressed until the voice is done (see _check_activity).
        else:
            self._end_activity()

    def read_selected_text(self) -> None:
        """Reads the text selected in the program in front, with this area's filters, replacements, translation,
        voice and speed (no picture, so no OCR)."""
        self._begin_activity()  # (This is also started straight from a hotkey, not only by _read.)
        self._read_given_text(selected_text_service.read_selection(ClipboardCopy()))

    def read_clipboard_text(self) -> None:
        """Reads what is on the clipboard now, the same way (no picture, so no OCR and no picker)."""
        self._begin_activity()
        self._read_given_text(QApplication.clipboard().text())

    def _read_given_text(self, text: str) -> None:
        options = self.read_options()
        if not text.strip():
            run_on_main_thread(lambda: self._on_recognized(ReadResult(""), options))
            return
        _reader.submit(
            lambda: process_text(text, options),
            on_done=lambda result: run_on_main_thread(lambda: self._on_recognized(result, options)),
            on_error=lambda error: run_on_main_thread(lambda: self._on_read_failed(error)),
        )

    def _ocr_engine_ready(self) -> bool:
        """Whether there is an OCR engine for this area. When there is none, the user is told (a pop-up) and the read
        ends. Areas that read text (selected text, the clipboard) never come here: they need no OCR."""
        if self.settings_page.engine_for_area(self.ocr_engine) is not None:
            return True
        self._finish_read()
        no_ocr_notice()
        return False

    def _begin_activity(self) -> None:
        """A read starts, by hotkey, by an automation or by the button: the tile looks pressed until it is all done."""
        self._spoke = False
        self._voice_seen = False
        self._quiet_looks = 0
        self._activity_timer.stop()
        if not self.active:
            self.active = True
            self.active_changed.emit(True)

    def _end_activity(self) -> None:
        self._activity_timer.stop()
        if self.active:
            self.active = False
            if shiboken6.isValid(self):
                self.active_changed.emit(False)

    def _check_activity(self) -> None:
        """While the voice is still saying what this area read the tile stays pressed; it goes back to normal when the voice has
        stopped (done, stopped with the Stop Reading hotkey, or cancelled). The voice may not have started yet when the read is over
        (it is still being made), so a voice that has not been heard yet is waited for, up to VOICE_WAIT_SECONDS."""
        if self.tts_service is None:
            self._end_activity()
            return
        if self.tts_service.is_speaking():
            self._voice_seen = True
            self._quiet_looks = 0
            return
        self._quiet_looks += 1
        if self._voice_seen and self._quiet_looks >= 2:
            self._end_activity()  # It spoke, and has been quiet for a moment (a pause between parts is not the end).
        elif not self._voice_seen and self._quiet_looks * self._activity_timer.interval() / 1000 >= VOICE_WAIT_SECONDS:
            self._end_activity()  # It never started.

    def _read(self, image: Image.Image | None = None) -> None:
        self._begin_activity()
        if self.read_clipboard:
            self.read_clipboard_text()
            return
        if self.ocr_engine == selected_text_service.SELECTED_TEXT:
            self.read_selected_text()
            return
        if self.region is None:
            self._finish_read()
            return
        if not self._ocr_engine_ready():
            return

        languages = translation_service.choose(self.translates, self.translate_from, self.translate_to)
        check =self.settings_page.language_check
        if languages and check is not None and not check(languages[0], self.ocr_engine):
            # The language read from doesn't fit the OCR language, and the user cancelled.
            self._finish_read()
            return

        options = self.read_options()
        try:
            if image is None:
                # Captured right now, on this thread, so the screenshot is
                # of the moment the read was asked for. Only the slow OCR
                # step runs in the background.
                image = capture_region(
                    (
                        self.region.x(),
                        self.region.y(),
                        self.region.x() + self.region.width(),
                        self.region.y() + self.region.height(),
                    ),
                    fullscreen_mode=self.settings_page.fullscreen_mode,
                )
        except Exception as error:
            self._on_read_failed(error)
            return

        _reader.submit(
            lambda: recognize(image, options),
            on_done=lambda result: run_on_main_thread(lambda: self._on_recognized(result, options)),
            on_error=lambda error: run_on_main_thread(lambda: self._on_read_failed(error)),
        )

    def _on_recognized(self, result: ReadResult, options: ReadOptions) -> None:
        if not shiboken6.isValid(self) or self._removed:
            self._finish_read()
            return  # The row was removed while its read was still running.
        try:
            speak_result(result, self.tts_service, options)
        except Exception as error:
            self._on_read_failed(error)
            return
        self._spoke = bool(result.text.strip()) and not result.only_already_read
        _shown_service_errors.clear()
        self.read_finished.emit(self, result)
        self._finish_read()

    def _on_read_failed(self, error: Exception) -> None:
        name = self.name_edit.text() if shiboken6.isValid(self) else "a removed area"
        logging.error("Read failed for '%s': %s", name, error)
        self._finish_read()
        if shiboken6.isValid(self) and self._uses_online_service():
            # Offline is the likely reason when an online voice, translator or OCR engine fails: look, and say so.
            def look() -> None:
                if not connectivity.check():
                    run_on_main_thread(lambda: self._say_offline(name))
                else:
                    # Online, so the service itself refused: its own words say why (a key that can't use it, a limit reached).
                    run_on_main_thread(lambda: self._say_service_error(name, error))

            threading.Thread(target=look, daemon=True).start()

    def _say_service_error(self, name: str, error: Exception) -> None:
        """A window with what the online service said. Shown once for the same words: a read that fails again and again
        (monitoring, say) must not pile up windows. A read that works clears it."""
        if not shiboken6.isValid(self) or not isinstance(error, (RuntimeError, ValueError, OSError)) or not str(error):
            return
        if str(error) in _shown_service_errors:
            return
        _shown_service_errors.add(str(error))
        box = QMessageBox(QMessageBox.Icon.Warning, "Online Service", f"\"{name}\" could not read.\n\n{error}", parent=self.window())
        box.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose)
        # The button is the person's own press, so going to Add-ons (to fix the key, or turn the service's API on) is fine.
        open_add_ons = box.addButton("Open Add-ons", QMessageBox.ButtonRole.ActionRole)
        box.addButton(QMessageBox.StandardButton.Close)
        show_add_ons = getattr(self.window(), "_show_add_ons", None)
        if show_add_ons is not None:
            open_add_ons.clicked.connect(show_add_ons)
        else:
            open_add_ons.hide()
        box.open()  # Not blocking: reading and hotkeys go on.

    def _uses_online_service(self) -> bool:
        """Whether this area reads with an online OCR engine, voice or translator (those stop working without internet)."""
        voice = self.chosen_voice() or ""
        online_voice = voice.startswith("[") and not voice.startswith(("[Piper]", "[Kokoro]"))
        online_ocr = ocr_service.is_online(self.settings_page.engine_for_area(self.ocr_engine))
        return online_voice or online_ocr or (self.translates and translation_service.is_online())

    def _say_offline(self, name: str) -> None:
        if shiboken6.isValid(self):
            self.settings_page.show_problem_notice(f"No internet connection, so \"{name}\" could not read. It uses an online service.")

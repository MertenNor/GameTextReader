"""Custom Voices: a panel that slides in over Voice Manager for making voices of
your own: start from an installed voice, change how it speaks, try it on a
sentence, save it. Opening it on a saved custom voice loads that voice's
settings to change. The panel only shows and asks; the voices are kept by
services/speech/voice_library_service.py.

A voice made from a Piper voice can change all four sliders; one made from a
Windows voice can only change the pitch, so the other sliders are hidden. A
voice made from a Kokoro voice can mix in a second voice and change the pitch, and
a premade voice mix (.npy file) can be imported as a voice of its own."""
import os
import threading
from collections.abc import Callable

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from services.speech import kokoro_service, online_voices, piper_service
from services.speech.tts_service import TtsService
from services.speech.voice_library_service import KOKORO as KOKORO_ENGINE
from services.speech.voice_library_service import PIPER, WINDOWS, CustomVoice, voice_library
from ui.widgets.locked_notice import DisabledCover
from ui.constants import (
    DANGER_BUTTON_STYLE,
    ERROR_TEXT_STYLE,
    SECONDARY_TEXT_STYLE,
    WARNING_TEXT_STYLE,
)
from ui.widgets.generating_indicator import GeneratingIndicator
from ui.widgets.play_icon import play_icon
from ui.widgets.setting_row import SettingRow
from ui.widgets.slide_panel import SlidePanel
from ui.voices.test_texts import TEST_TEXTS
from ui.voices.voice_columns import CUSTOM, KOKORO, KeepTextColorDelegate, VoiceComboBox, group_of, is_online_group

MIN_WIDTH = 620
# The list of saved custom voices on the left and the name field at the bottom of the
# settings column are this wide.
LIST_WIDTH = 160
NO_BLEND = "None"
NEEDS_TWO_VOICES = "To mix voices, download at least two Kokoro voices in Download or Add Voices."
SAVED_TEXT = "Custom Voice Saved!"


class _ImportMixDialog(QDialog):
    """Asks what to call an imported voice mix and which language it speaks (a mix's file
    doesn't say)."""

    def __init__(self, file_name: str, parent: QWidget) -> None:
        super().__init__(parent)
        self.setWindowTitle("Import Voice Mix")
        layout = QVBoxLayout(self)
        layout.addWidget(QLabel(f"Importing {file_name}", self))
        layout.addWidget(QLabel("Name:", self))
        self.name_edit = QLineEdit(self)
        self.name_edit.setAccessibleName("Name")
        layout.addWidget(self.name_edit)
        layout.addWidget(QLabel("Language the voice mix speaks:", self))
        self.language_combo = QComboBox(self)
        self.language_combo.setAccessibleName("Language")
        for letter, name in kokoro_service.languages():
            self.language_combo.addItem(name, letter)
        layout.addWidget(self.language_combo)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, self)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        self.name_edit.setFocus()


class CustomVoicesPanel(SlidePanel):
    # A custom voice was saved or deleted (so lists can update).
    voices_changed = Signal()
    # The download of the voices a mix needs ended: "" or an error message.
    _missing_done = Signal(str)

    def __init__(self, tts_service: TtsService, system_voices: Callable[[], list[str]], parent: QWidget) -> None:
        super().__init__(parent, "customVoicesPanel")
        self.tts_service = tts_service
        self._system_voices = system_voices
        # The saved custom voice being changed, or None for a new one.
        self._editing: str | None = None
        # The speaker to show when a loaded voice's speakers are listed (see _fill_speakers).
        self._pending_speaker = 0
        # The voice as it was when it was loaded, saved or started: what "unsaved" is measured against.
        self._baseline: CustomVoice | None = None
        self._discard_ok = False
        # The imported voice mix being changed, when that's what's loaded.
        self._imported: CustomVoice | None = None
        # The Kokoro voices a loaded mix needs that aren't downloaded.
        self._missing: list = []
        self._text_index = 0
        self._missing_done.connect(self._on_missing_downloaded)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 6, 16, 6)
        layout.setSpacing(4)

        header = QHBoxLayout()
        title = QLabel("Create Custom Voice", self)
        title.setStyleSheet("font-size: 14px; font-weight: bold;")
        header.addWidget(title)
        header.addStretch()
        close_button = QPushButton("Close", self)
        close_button.setAccessibleDescription("Close Create Custom Voice")
        close_button.clicked.connect(self._close)
        header.addWidget(close_button)
        layout.addLayout(header)

        self._note = QLabel(self)
        self._note.setWordWrap(True)
        self._note.setStyleSheet(ERROR_TEXT_STYLE)
        layout.addWidget(self._note)

        body = QHBoxLayout()
        body.setSpacing(16)

        left = QVBoxLayout()
        left.addWidget(QLabel("Your Custom Voices", self))
        self._list = QListWidget(self)
        self._list.setAccessibleName("Your Custom Voices")
        self._list.setItemDelegate(KeepTextColorDelegate(self._list))
        self._list.setFixedWidth(LIST_WIDTH)
        self._list.currentRowChanged.connect(self._on_list_row_changed)
        left.addWidget(self._list, 1)
        self._delete_button = QPushButton("Delete Voice", self)
        self._delete_button.setStyleSheet(DANGER_BUTTON_STYLE)
        self._delete_button.setAccessibleDescription("Delete the selected custom voice")
        self._delete_button.clicked.connect(self._on_delete)
        left.addWidget(self._delete_button)
        body.addLayout(left)

        right = QVBoxLayout()
        right.setSpacing(2)
        name_row = QHBoxLayout()
        name_row.addWidget(QLabel("Based on:", self))
        self._base_combo = VoiceComboBox(self)
        self._base_combo.setAccessibleName("Based on")
        self._base_combo.setAccessibleDescription("The installed voice this custom voice is made from")
        self._base_combo.currentIndexChanged.connect(self._on_base_changed)
        name_row.addWidget(self._base_combo, 1)
        right.addLayout(name_row)
        # For a voice made from an online one: what that means, and that only the pitch can be changed.
        self._online_note = QLabel(
            "This is an online voice: the text is sent over the internet, and what you read counts toward its "
            "usage (also while you listen to a test). Only the pitch can be changed.",
            self,
        )
        self._online_note.setWordWrap(True)
        self._online_note.setStyleSheet(WARNING_TEXT_STYLE)
        self._online_note.hide()
        right.addWidget(self._online_note)

        # Mixing in a second voice: only for a voice made from Kokoro.
        self._blend_box = QWidget(self)
        blend_layout = QVBoxLayout(self._blend_box)
        blend_layout.setContentsMargins(0, 0, 0, 0)
        blend_layout.setSpacing(2)
        # The choice of a second voice, or (with only one voice downloaded) what's needed to mix.
        self._blend_choose = QWidget(self._blend_box)
        blend_row = QHBoxLayout(self._blend_choose)
        blend_row.setContentsMargins(0, 0, 0, 0)
        blend_row.addWidget(QLabel("Mix in:", self._blend_choose))
        self._blend_combo = QComboBox(self._blend_choose)
        self._blend_combo.setAccessibleName("Mix in")
        self._blend_combo.setAccessibleDescription("A second Kokoro voice to blend into this one, or None")
        self._blend_combo.currentIndexChanged.connect(self._on_blend_choice_changed)
        blend_row.addWidget(self._blend_combo, 1)
        blend_layout.addWidget(self._blend_choose)
        self._blend_note = QLabel(NEEDS_TWO_VOICES, self._blend_box)
        self._blend_note.setWordWrap(True)
        self._blend_note.setStyleSheet(SECONDARY_TEXT_STYLE)
        blend_layout.addWidget(self._blend_note)
        self._blend = SettingRow(
            "Mix Amount", "How much of the second voice is blended in. 0 is only the first voice.",
            0.0, 100.0, 50.0, 0, self._blend_box, suffix="%", step=5, page_step=10,
        )
        blend_layout.addWidget(self._blend)
        right.addWidget(self._blend_box)

        # A Piper voice with several speakers: which one talks.
        self._speaker_box = QWidget(self)
        speaker_row = QHBoxLayout(self._speaker_box)
        speaker_row.setContentsMargins(0, 0, 0, 0)
        speaker_row.addWidget(QLabel("Speaker:", self._speaker_box))
        self._speaker_combo = QComboBox(self._speaker_box)
        self._speaker_combo.setAccessibleName("Speaker")
        self._speaker_combo.setAccessibleDescription("This voice has several speakers. Pick which one talks")
        self._speaker_combo.currentIndexChanged.connect(self._update_buttons)
        speaker_row.addWidget(self._speaker_combo, 1)
        right.addWidget(self._speaker_box)

        self._expressiveness = SettingRow(
            "Expressiveness", "How lively the voice sounds. Higher varies its tone more.",
            0.0, 2.0, piper_service.DEFAULT_NOISE_SCALE, 3, self,
        )
        self._rhythm = SettingRow(
            "Speaking Rhythm", "How much the timing of the speech varies.",
            0.0, 2.0, piper_service.DEFAULT_NOISE_W, 3, self,
        )
        self._pause = SettingRow(
            "Sentence Pause", "Seconds of quiet after each sentence.",
            0.0, 5.0, piper_service.DEFAULT_SENTENCE_SILENCE, 2, self,
        )
        self._pitch = SettingRow(
            "Pitch", "Higher or lower voice, in half steps.",
            piper_service.PITCH_MIN, piper_service.PITCH_MAX, 0.0, 1, self,
        )  # (Kokoro's pitch range is the same.)
        # The settings only a Piper voice can change.
        self._piper_only = (self._expressiveness, self._rhythm, self._pause)
        for row in (*self._piper_only, self._pitch):
            right.addWidget(row)

        # On a line of its own under the last number box, which also sets the name and
        # save row apart from the sliders.
        reset_row = QHBoxLayout()
        reset_row.addStretch()
        self._reset_button = QPushButton("Reset Sliders", self)
        self._reset_button.setAccessibleDescription("Set the sliders back to normal")
        self._reset_button.clicked.connect(self._reset_sliders)
        reset_row.addWidget(self._reset_button)
        right.addLayout(reset_row)
        # Under Reset Sliders, only with a Kokoro voice.
        self._import_box = QWidget(self)
        import_row = QHBoxLayout(self._import_box)
        import_row.setContentsMargins(0, 0, 0, 0)
        import_row.addStretch()
        self._import_button = QPushButton("Import Mix...", self._import_box)
        self._import_button.setAccessibleDescription(
            "Add a premade Kokoro voice mix, a .npy file, as a custom voice"
        )
        self._import_button.clicked.connect(self._on_import_mix)
        import_row.addWidget(self._import_button)
        DisabledCover(
            self._import_button,
            lambda: "Import Mix needs the Kokoro add-on. Install it in the Add-ons tab first.",
            "Needs Kokoro",
        )
        right.addWidget(self._import_box)
        right.addSpacing(4)

        right.addWidget(QLabel("Test Text:", self))
        self._text_edit = QPlainTextEdit(self)
        self._text_edit.setAccessibleName("Test Text")
        self._text_edit.setAccessibleDescription("The text Listen reads. Change it to anything you like")
        self._text_edit.setMaximumHeight(60)
        right.addWidget(self._text_edit)

        listen_row = QHBoxLayout()
        self._listen_button = QPushButton(play_icon(), "Listen", self)
        self._listen_button.setAccessibleName("Listen")
        self._listen_button.setAccessibleDescription("Hear the test text in the voice as it's set now")
        self._listen_button.clicked.connect(self._on_listen)
        listen_row.addWidget(self._listen_button)
        self._next_text_button = QPushButton(self)
        self._next_text_button.setAccessibleDescription("Show the next sample sentence to try the voice on")
        self._next_text_button.clicked.connect(self._on_next_text)
        listen_row.addWidget(self._next_text_button)
        # Shows Generating... while the voice is being made, and that a voice was saved.
        self._indicator = GeneratingIndicator(self.tts_service, self)
        listen_row.addWidget(self._indicator)
        listen_row.addStretch()
        right.addLayout(listen_row)

        # Last in the settings column, with a line of space above it. The name is as wide as
        # the list on the left (less only if the column is too narrow for the buttons).
        right.addSpacing(6)
        save_row = QHBoxLayout()
        self._name_edit = QLineEdit(self)
        self._name_edit.setAccessibleName("Name")
        self._name_edit.setPlaceholderText("Custom name")
        self._name_edit.setMaximumWidth(LIST_WIDTH)
        self._name_edit.setMinimumWidth(90)
        self._name_edit.textChanged.connect(self._update_buttons)
        save_row.addWidget(self._name_edit, 1)
        # The name decides: the loaded voice's name asks whether to override it, any other
        # name saves a new voice.
        self._save_button = QPushButton("Save Voice", self)
        self._save_button.setAccessibleDescription(
            "Save this custom voice. The name of the loaded voice overrides it, a new name saves a new voice"
        )
        self._save_button.setToolTip(
            "The name of the loaded voice overrides it.\nA new name saves a new voice."
        )
        self._save_button.clicked.connect(self._on_save_clicked)
        save_row.addWidget(self._save_button)
        save_row.addStretch()
        right.addLayout(save_row)

        # Only takes room while it has something to say.
        self._status = QLabel(self)
        self._status.setWordWrap(True)
        self._status.hide()
        right.addWidget(self._status)
        # Under the status that says a mix needs voices that aren't downloaded.
        self._missing_button = QPushButton("Download Missing Voices", self)
        self._missing_button.setAccessibleDescription("Download the voices this mix is made from")
        self._missing_button.clicked.connect(self._on_download_missing)
        self._missing_button.hide()
        right.addWidget(self._missing_button, 0, Qt.AlignmentFlag.AlignLeft)
        right.addStretch()
        body.addLayout(right, 1)
        layout.addLayout(body, 1)
        self.focus_widget = self._base_combo
        self._show_test_text()

    def panel_width(self, page_width: int) -> int:
        return min(page_width, max(MIN_WIDTH, page_width // 2))

    def slide_in(self, voice: str | None = None) -> None:
        """Opens for a new voice made from `voice`, or on `voice` itself when it's a
        custom voice."""
        self._load_bases()
        custom = voice_library.custom_by_label(voice) if voice else None
        self._fill_list(select=custom.name if custom else None)
        if custom is None:
            self._start_new(voice if voice and group_of(voice) != CUSTOM else None)
        super().slide_in()

    # -- the lists --------------------------------------------------------------------------

    def _load_bases(self) -> None:
        """The voices a custom voice can be made from: every installed voice (and online voice added to My Voices)
        but custom ones."""
        available = voice_library.available(self._system_voices())
        numbers = {voice: number for number, voice in enumerate(available, start=1)}
        self._base_combo.blockSignals(True)
        self._base_combo.fill([(numbers[voice], voice) for voice in available if group_of(voice) != CUSTOM])
        self._base_combo.blockSignals(False)
        self._note.setText("" if self._base_combo.count() else "There are no installed voices to make a custom voice from.")
        self._note.setVisible(bool(self._note.text()))

    def _fill_list(self, select: str | None = None) -> None:
        self._list.blockSignals(True)
        self._list.clear()
        for voice in voice_library.custom_voices:
            self._list.addItem(voice.name)
        self._list.blockSignals(False)
        matches = self._list.findItems(select, Qt.MatchFlag.MatchExactly) if select else []
        # Picking one loads its settings, which is what opening on a custom voice wants too.
        self._list.setCurrentRow(self._list.row(matches[0]) if matches else -1)
        self._update_buttons()

    def _base_label_of(self, voice: CustomVoice) -> str:
        """The name the voice a custom voice is made from is listed by."""
        if voice.engine == WINDOWS:
            return voice.base
        online = online_voices.ENGINES.get(voice.engine)
        if online is not None:
            return online.label_for_key(voice.base)
        if voice.engine == KOKORO_ENGINE:
            return kokoro_service.label_for_key(voice.base)
        return piper_service.label_for_key(voice.base)

    def _on_list_row_changed(self, row: int) -> None:
        item = self._list.item(row) if row >= 0 else None
        voice = voice_library.custom(item.text()) if item else None
        if voice is None:
            return
        self._editing = voice.name
        self._name_edit.setText(voice.name)
        self._expressiveness.set_value(voice.noise_scale)
        self._rhythm.set_value(voice.noise_w)
        self._pause.set_value(voice.sentence_silence)
        self._pitch.set_value(voice.pitch)
        self._pending_speaker = voice.speaker
        if voice.mix_file:
            # An imported mix isn't made from a voice: its name and pitch are what can change.
            self._imported = voice
            self._base_combo.setCurrentIndex(-1)
            self._set_status("This is an imported voice mix. You can change its pitch or its name.")
            self._on_base_changed()
            return
        self._imported = None
        index = self._base_combo.findData(self._base_label_of(voice))
        self._base_combo.setCurrentIndex(index if index >= 0 else -1)
        self._load_blend_choices(voice.blend_with)
        if voice.blend_with:
            self._blend.set_value(voice.blend)
        self._show_missing(voice)
        if not self._missing:
            self._set_status("" if index >= 0 else "The voice this is made from isn't installed any more.")
        self._on_base_changed()
        self._remember_state()

    def _show_missing(self, voice: CustomVoice) -> None:
        """If a Kokoro mix is made from voices that aren't downloaded, says which, with a
        button to download them."""
        self._missing = []
        if voice.engine == KOKORO_ENGINE and kokoro_service.is_installed():
            have = set(kokoro_service.voice_keys())
            wanted = {key for key in (voice.base, voice.blend_with) if key and key not in have}
            self._missing = [item for item in kokoro_service.catalog() if item.key in wanted]
        self._missing_button.setVisible(bool(self._missing))
        if self._missing:
            names = ", ".join(f"{item.name} ({item.language_name})" for item in self._missing)
            count = "a voice" if len(self._missing) == 1 else "voices"
            self._set_status(f"This mix needs {count} that isn't downloaded: {names}.")

    def _on_download_missing(self) -> None:
        missing = list(self._missing)
        self._missing_button.setEnabled(False)
        self._show_status("Downloading...")

        def work() -> None:
            try:
                for item in missing:
                    kokoro_service.install_voice(item, lambda _fraction: None, lambda: False)
            except (OSError, ValueError) as error:
                self._missing_done.emit(f"Couldn't finish downloading: {error}")
                return
            self._missing_done.emit("")

        threading.Thread(target=work, daemon=True).start()

    def _on_missing_downloaded(self, error: str) -> None:
        self._missing_button.setEnabled(True)
        if error:
            self._show_status(error)
            return
        # The voices are there now: load the mix again with them.
        name = self._editing
        self._load_bases()
        self._fill_list(select=name)
        self._show_status("The voices are downloaded.")
        self.voices_changed.emit()

    # -- editing --------------------------------------------------------------------------------

    def _start_new(self, base: str | None) -> None:
        self._editing = None
        self._imported = None
        self._missing = []
        self._missing_button.hide()
        self._list.blockSignals(True)
        self._list.setCurrentRow(-1)
        self._list.blockSignals(False)
        self._name_edit.clear()
        index = self._base_combo.findData(base) if base else -1
        self._base_combo.setCurrentIndex(index if index >= 0 else (0 if self._base_combo.count() else -1))
        self._reset_sliders()
        self._pending_speaker = 0
        self._set_status("")
        self._on_base_changed()
        self._remember_state()

    def _reset_sliders(self) -> None:
        for row in (*self._piper_only, self._pitch, self._blend):
            row.set_value(row.default)
        self._blend_combo.setCurrentIndex(0)
        self._speaker_combo.setCurrentIndex(0)

    def _fill_speakers(self, base: str | None) -> None:
        """The Speaker choice: only for a Piper voice that has several speakers."""
        key = next((k for k in piper_service.installed_keys() if piper_service.label_for_key(k) == base), None)
        found = piper_service.speakers(key) if key is not None else []
        self._speaker_combo.blockSignals(True)
        self._speaker_combo.clear()
        for number, name in found:
            self._speaker_combo.addItem(f"Speaker {number + 1}: {name}" if name else f"Speaker {number + 1}", number)
        self._speaker_combo.setCurrentIndex(max(self._speaker_combo.findData(self._pending_speaker), 0))
        self._speaker_combo.blockSignals(False)
        self._pending_speaker = 0
        self._speaker_box.setVisible(bool(found))

    def _on_base_changed(self) -> None:
        """Greys out the sliders the chosen voice can't use, and shows the mixing for a
        Kokoro voice."""
        base = self._base_combo.currentData()
        group = group_of(base) if base is not None else None
        windows = group == WINDOWS
        online = group is not None and is_online_group(group)
        kokoro = group == KOKORO or self._imported is not None
        self._fill_speakers(base if group == PIPER else None)
        # Settings the voice can't use are hidden, which leaves room for the ones it can.
        for row in self._piper_only:
            row.setVisible(not (windows or kokoro or online))
        self._online_note.setVisible(online)
        # A saved imported mix can't be remade from another voice; only its name and pitch change.
        self._base_combo.setEnabled(self._imported is None)
        self._blend_box.setVisible(group == KOKORO and self._imported is None)
        self._import_box.setVisible(kokoro)
        if group == KOKORO and self._imported is None:
            self._load_blend_choices(self._blend_combo.currentData() or "")
        self._base_combo.setToolTip(self._base_combo.currentText())
        self._update_buttons()

    def _load_blend_choices(self, chosen: str = "") -> None:
        """The voices that can be mixed into the base: the other downloaded Kokoro voices."""
        base_key = kokoro_service.key_for_label(self._base_combo.currentData() or "")
        self._blend_combo.blockSignals(True)
        self._blend_combo.clear()
        self._blend_combo.addItem(NO_BLEND, "")
        for key in kokoro_service.voice_keys():
            if key != base_key:
                self._blend_combo.addItem(kokoro_service.label_for_key(key).removeprefix(kokoro_service.VOICE_PREFIX), key)
        index = self._blend_combo.findData(chosen)
        self._blend_combo.setCurrentIndex(max(index, 0))
        self._blend_combo.blockSignals(False)
        # With no other voice downloaded there's nothing to mix in: say what's needed instead.
        has_choices = self._blend_combo.count() > 1
        self._blend_choose.setVisible(has_choices)
        self._blend_note.setVisible(not has_choices)
        self._on_blend_choice_changed()

    def _on_blend_choice_changed(self) -> None:
        self._blend.setVisible(bool(self._blend_combo.currentData()))
        self._update_buttons()

    def _current_voice(self) -> CustomVoice | None:
        """The custom voice as it's set now, saved or not."""
        name = self._name_edit.text().strip()
        if self._imported is not None:
            return CustomVoice(
                name, KOKORO_ENGINE, "", pitch=self._pitch.value(),
                mix_file=self._imported.mix_file, language=self._imported.language,
            )
        base = self._base_combo.currentData()
        if base is None:
            return None
        if group_of(base) == WINDOWS:
            return CustomVoice(name, WINDOWS, base, pitch=self._pitch.value())
        if is_online_group(group_of(base)):
            online = online_voices.engine_for_label(base)
            key = online.key_for_label(base) if online is not None else None
            if key is None:
                return None
            return CustomVoice(name, online.ID, key, pitch=self._pitch.value())
        if group_of(base) == KOKORO:
            key = kokoro_service.key_for_label(base)
            if key is None:
                return None
            second = self._blend_combo.currentData() or ""
            return CustomVoice(
                name, KOKORO_ENGINE, key, pitch=self._pitch.value(),
                blend_with=second, blend=self._blend.value() if second else 0.0,
            )
        key = next((k for k in piper_service.installed_keys() if piper_service.label_for_key(k) == base), None)
        if key is None:
            return None
        speaker = self._speaker_combo.currentData() if self._speaker_box.isVisibleTo(self) else 0
        return CustomVoice(
            name, PIPER, key, self._expressiveness.value(), self._rhythm.value(), self._pause.value(), self._pitch.value(),
            speaker=speaker or 0,
        )

    def _update_buttons(self) -> None:
        voice = self._current_voice()
        # Not while a mix is missing voices: it would sound, or save, differently than it was made.
        self._listen_button.setEnabled(voice is not None and not self._missing)
        can_save = voice is not None and bool(self._name_edit.text().strip()) and not self._missing
        loaded = self._editing is not None
        self._save_button.setEnabled(can_save)
        self._delete_button.setEnabled(loaded)
        self._import_button.setEnabled(kokoro_service.is_installed())

    def _show_test_text(self) -> None:
        self._text_edit.setPlainText(TEST_TEXTS[self._text_index])
        self._next_text_button.setText(f"Next Text ({self._text_index + 1}/{len(TEST_TEXTS)})")

    def _on_next_text(self) -> None:
        self._text_index = (self._text_index + 1) % len(TEST_TEXTS)
        self._show_test_text()

    def _on_listen(self) -> None:
        voice = self._current_voice()
        text = self._text_edit.toPlainText()
        if voice is None or not text.strip():
            return
        self.tts_service.set_custom_voice(voice)
        self.tts_service.speak(text)
        self._indicator.watch()

    def _remember_state(self) -> None:
        self._baseline = self._current_voice()

    def _has_unsaved_edits(self) -> bool:
        """Whether the sliders or the name differ from the voice as it was loaded, saved or started."""
        current = self._current_voice()
        return self._baseline is not None and current is not None and current != self._baseline

    def can_close(self) -> bool:
        """Edits that weren't saved are asked about, so closing the panel doesn't drop them silently."""
        if self._discard_ok or not self._has_unsaved_edits():
            return True
        box = QMessageBox(
            QMessageBox.Icon.Warning,
            "Create Custom Voice",
            "This voice has changes that are not saved.\nIf you close this, they are lost.",
            parent=self,
        )
        save = box.addButton("Save Voice", QMessageBox.ButtonRole.AcceptRole)
        box.addButton("Close Without Saving", QMessageBox.ButtonRole.DestructiveRole)
        stay = box.addButton("Keep Editing", QMessageBox.ButtonRole.RejectRole)
        save.setEnabled(self._save_button.isEnabled())
        box.setDefaultButton(stay)
        box.exec()
        clicked = box.clickedButton()
        if clicked is stay or clicked is None:
            return False
        if clicked is save:
            self._on_save_clicked()
            return not self._has_unsaved_edits()
        return True

    def _close(self) -> None:
        if not self.can_close():
            return
        self._indicator.stop()
        self.tts_service.stop()
        self._discard_ok = True  # Already asked.
        try:
            self.slide_out()
        finally:
            self._discard_ok = False

    def _on_save_clicked(self) -> None:
        """The name of the loaded voice overrides it, after asking. Any other name (or no
        voice loaded) saves a new voice, if no other custom voice has that name."""
        voice = self._current_voice()
        if voice is None or not voice.name:
            return
        if self._editing is not None and voice.name.lower() == self._editing.lower():
            if self._confirm_override(self._editing):
                self._save(replacing=self._editing)
        else:
            self._save(replacing=None)

    def _confirm_override(self, saved_name: str) -> bool:
        """Short lines, quick to read."""
        text = f"Override this voice?\n\n{saved_name}\n\nThe old settings are lost."
        box = QMessageBox(QMessageBox.Icon.Question, "Create Custom Voice", text, parent=self)
        override = box.addButton("Override", QMessageBox.ButtonRole.AcceptRole)
        cancel = box.addButton(QMessageBox.StandardButton.Cancel)
        box.setDefaultButton(cancel)
        box.exec()
        return box.clickedButton() is override

    def _name_is_free(self, name: str, replacing: str | None) -> bool:
        """Whether no other custom voice has the name (the one being replaced doesn't count)."""
        existing = voice_library.custom(name)
        return existing is None or existing.name == replacing

    def _show_name_taken(self, name: str) -> None:
        self._show_status(f"There's already a custom voice called {name}. Pick another name.")

    def _save(self, replacing: str | None) -> None:
        """Saves the voice as it's set now: over the saved voice named `replacing`, or as
        a voice of its own (None), which needs a name no other custom voice has."""
        voice = self._current_voice()
        if voice is None or not voice.name:
            return
        if not self._name_is_free(voice.name, replacing):
            self._show_name_taken(voice.name)
            return
        voice_library.save_custom(voice, replacing=replacing)
        self._fill_list(select=voice.name)
        self._remember_state()
        self._set_status("")
        self._indicator.flash(SAVED_TEXT)
        self.voices_changed.emit()

    def _on_delete(self) -> None:
        if self._editing is None:
            return
        name = self._editing
        answer = QMessageBox.question(self, "Create Custom Voice", f"Delete the custom voice {name}?")
        if answer != QMessageBox.StandardButton.Yes:
            return
        base = self._base_combo.currentData()
        voice_library.delete_custom(name)
        self._fill_list()
        self._start_new(base)
        self._show_status(f"Deleted {name}.")
        self.voices_changed.emit()

    def _on_import_mix(self) -> None:
        """Adds a premade voice mix (.npy file) as a custom voice of its own."""
        path, _ = QFileDialog.getOpenFileName(self, "Import Voice Mix", "", "Voice mixes (*.npy)")
        if not path:
            return
        dialog = _ImportMixDialog(os.path.basename(path), self)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        name = dialog.name_edit.text().strip()
        if not name:
            self._show_status("Give the voice mix a name.")
            return
        if not self._name_is_free(name, None):
            self._show_name_taken(name)
            return
        try:
            saved = kokoro_service.import_mix(path, name)
        except ValueError as error:
            self._show_status(str(error))
            return
        voice = CustomVoice(name, KOKORO_ENGINE, "", mix_file=saved, language=dialog.language_combo.currentData())
        voice_library.save_custom(voice)
        self._fill_list(select=name)
        self._indicator.flash(SAVED_TEXT)
        self.voices_changed.emit()

    def _set_status(self, text: str) -> None:
        self._status.setText(text)
        self._status.setVisible(bool(text))

    def _show_status(self, text: str) -> None:
        self._set_status(text)
        QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, text))

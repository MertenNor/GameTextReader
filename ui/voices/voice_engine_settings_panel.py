"""Voice engine settings: a section of an engine's panel on the Add-ons page (Piper or Kokoro) with
how it turns text into speech: when it starts speaking and how it cuts the text. The section only
shows and asks; the speaking is done by services/speech/chunk_speaker.py."""
from PySide6.QtCore import Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QButtonGroup,
    QFrame,
    QHBoxLayout,
    QLabel,
    QRadioButton,
    QVBoxLayout,
    QWidget,
)

from services.system.app_settings_service import AppSettings
from services.speech.chunk_speaker import (
    SPLIT_MODES,
    SPLIT_SENTENCES,
    SPLIT_SMART,
    START_IMMEDIATELY,
    START_MODES,
    START_WAIT,
)
from ui.constants import SECONDARY_TEXT_STYLE

PIPER, KOKORO = "piper", "kokoro"
# Lines an explanation up with its radio button's text.
EXPLANATION_INDENT = 22


class VoiceEngineSettings(QWidget):
    """The settings of one voice engine (PIPER or KOKORO), under a "Settings" heading."""

    # A choice was changed (the values are read back with fill_settings).
    changed = Signal()

    def __init__(self, parent: QWidget, engine: str, name: str) -> None:
        super().__init__(parent)
        defaults = AppSettings()
        # What each engine starts with, so that choice can be marked "(default)".
        self._defaults = {
            PIPER: {"start": defaults.piper_start_mode, "split": defaults.piper_split_mode},
            KOKORO: {"start": defaults.kokoro_start_mode, "split": defaults.kokoro_split_mode},
        }[engine]
        # What's chosen.
        self._values = dict(self._defaults)
        self._engine = engine
        self._showing = False

        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(6)

        heading = QHBoxLayout()
        title = QLabel("Settings", self)
        title.setStyleSheet("font-weight: bold; font-size: 14px;")
        heading.addWidget(title)
        line = QFrame(self)
        line.setFrameShape(QFrame.Shape.HLine)
        line.setStyleSheet("color: #b9c7d6;")
        heading.addWidget(line, 1)
        layout.addLayout(heading)

        self._choice_texts: dict[QRadioButton, str] = {}
        self._start_buttons = self._add_choices(
            layout,
            "When to start speaking",
            "start",
            [
                (START_IMMEDIATELY, "Immediately", "Speaks each part as soon as it is ready. It starts sooner."),
                (START_WAIT, "Wait", "Makes all the text first, then speaks it. There are no small pauses in the middle."),
            ],
        )
        self._split_buttons = self._add_choices(
            layout,
            "How to split the text",
            "split",
            [
                (SPLIT_SMART, "Smart", "Also splits long sentences at their commas."),
                (SPLIT_SENTENCES, "Sentences only", "Splits only at . ! ?"),
            ],
        )

        footer = QLabel(f"These settings are for every {name} voice, in the whole app.", self)
        footer.setWordWrap(True)
        footer.setStyleSheet(SECONDARY_TEXT_STYLE)
        layout.addWidget(footer)
        self._show_values()

    def _add_choices(self, layout: QVBoxLayout, heading: str, key: str, choices: list[tuple[str, str, str]]) -> dict:
        """A bold heading, then a radio button for each choice with a grey line under it."""
        title = QLabel(heading, self)
        title.setStyleSheet("font-weight: bold;")
        layout.addWidget(title)
        group = QButtonGroup(self)
        buttons: dict[str, QRadioButton] = {}
        for value, text, explanation in choices:
            button = QRadioButton(text, self)
            self._choice_texts[button] = text
            button.setAccessibleDescription(explanation)
            group.addButton(button)
            buttons[value] = button
            button.toggled.connect(lambda checked, value=value: checked and self._on_choice(key, value))
            layout.addWidget(button)
            note = QLabel(explanation, self)
            note.setWordWrap(True)
            note.setStyleSheet(SECONDARY_TEXT_STYLE)
            note.setContentsMargins(EXPLANATION_INDENT, 0, 0, 0)
            layout.addWidget(note)
        return buttons

    def _show_values(self) -> None:
        """Puts what's chosen for the engine into the controls, without calling that a change."""
        values = self._values
        self._showing = True
        try:
            for key, buttons in (("start", self._start_buttons), ("split", self._split_buttons)):
                for value, button in buttons.items():
                    is_default = value == self._defaults[key]
                    button.setText(self._choice_texts[button] + (" (default)" if is_default else ""))
                    # The default choice is in bold.
                    font = QFont(button.font())
                    font.setBold(is_default)
                    button.setFont(font)
            self._start_buttons[values["start"]].setChecked(True)
            self._split_buttons[values["split"]].setChecked(True)
        finally:
            self._showing = False

    def _on_choice(self, key: str, value: str) -> None:
        if self._showing:
            return
        self._values[key] = value
        self.changed.emit()

    # -- saved settings --------------------------------------------------------------------

    def apply_settings(self, settings: AppSettings) -> None:
        """Takes the saved settings, whatever's in the file (a value it doesn't know is skipped)."""
        start = getattr(settings, f"{self._engine}_start_mode")
        split = getattr(settings, f"{self._engine}_split_mode")
        if start in START_MODES:
            self._values["start"] = start
        if split in SPLIT_MODES:
            self._values["split"] = split
        self._show_values()

    def fill_settings(self, settings: AppSettings) -> None:
        setattr(settings, f"{self._engine}_start_mode", self._values["start"])
        setattr(settings, f"{self._engine}_split_mode", self._values["split"])

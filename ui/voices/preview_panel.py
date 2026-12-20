"""Voice Preview: a panel that slides in over Voice Manager for hearing any
installed voice say a sentence you type. The panel only shows and asks;
speaking goes through the same services every read uses."""
from collections.abc import Callable

from PySide6.QtCore import QTimer
from PySide6.QtWidgets import (
    QHBoxLayout,
    QLabel,
    QPlainTextEdit,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from services.automation import read_service
from services.speech.tts_service import SPEED_DEFAULT, SPEED_MAX, SPEED_MIN, TtsService
from ui.widgets.generating_indicator import GeneratingIndicator
from ui.widgets.play_icon import play_icon
from ui.constants import SECONDARY_TEXT_STYLE
from ui.widgets.setting_row import SettingRow
from ui.widgets.slide_panel import SlidePanel
from ui.voices.test_texts import TEST_TEXTS
from ui.voices.voice_columns import SPEED_LIMIT_NOTE, VoiceComboBox, has_speed_limit

MIN_WIDTH = 460
# How often Stop checks whether anything is still being said.
STOP_CHECK_MS = 150


class PreviewPanel(SlidePanel):
    def __init__(self, tts_service: TtsService, installed_voices: Callable[[], list[str]], parent: QWidget) -> None:
        """installed_voices gives every installed voice's name, in the order they're numbered."""
        super().__init__(parent, "previewPanel")
        self.tts_service = tts_service
        self._installed_voices = installed_voices
        self._text_index = 0

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(10)

        header = QHBoxLayout()
        title = QLabel("Voice Preview", self)
        title.setStyleSheet("font-size: 14px; font-weight: bold;")
        header.addWidget(title)
        header.addStretch()
        close_button = QPushButton("Close", self)
        close_button.setAccessibleDescription("Close Voice Preview")
        close_button.clicked.connect(self._close)
        header.addWidget(close_button)
        layout.addLayout(header)

        layout.addWidget(QLabel("Voice:", self))
        self._voice_combo = VoiceComboBox(self)
        self._voice_combo.setAccessibleName("Voice to preview")
        layout.addWidget(self._voice_combo)

        layout.addWidget(QLabel("Text to read:", self))
        self._text_edit = QPlainTextEdit(self)
        self._text_edit.setAccessibleName("Text to read")
        self._text_edit.setAccessibleDescription("Type anything you want to hear the voice say")
        self._text_edit.setMaximumHeight(60)
        layout.addWidget(self._text_edit)

        # The slider and the number move together.
        self._speed = SettingRow(
            "Read Speed", "How fast the voice reads, in percent of its normal speed.",
            SPEED_MIN, SPEED_MAX, SPEED_DEFAULT, 0, self, suffix="%", step=10, page_step=50,
        )
        layout.addWidget(self._speed)
        # Only shown for a voice that stops getting faster at some point.
        self._speed_note = QLabel(SPEED_LIMIT_NOTE, self)
        self._speed_note.setStyleSheet(SECONDARY_TEXT_STYLE)
        self._speed_note.setWordWrap(True)
        layout.addWidget(self._speed_note)
        self._voice_combo.currentIndexChanged.connect(self._update_speed_note)
        self._update_speed_note()

        buttons = QHBoxLayout()
        self._play_button = QPushButton(play_icon(), "Listen", self)
        self._play_button.setAccessibleName("Listen")
        self._play_button.clicked.connect(self._on_play)
        buttons.addWidget(self._play_button)
        self._stop_button = QPushButton("Stop", self)
        self._stop_button.setEnabled(False)
        self._stop_button.clicked.connect(self._on_stop)
        buttons.addWidget(self._stop_button)
        self._next_text_button = QPushButton(self)
        self._next_text_button.setAccessibleDescription("Show the next sample sentence to try the voice on")
        self._next_text_button.clicked.connect(self._on_next_text)
        buttons.addWidget(self._next_text_button)
        # Shows Generating... while the voice is being made.
        self._indicator = GeneratingIndicator(self.tts_service, self)
        buttons.addWidget(self._indicator)
        buttons.addStretch()
        layout.addLayout(buttons)

        layout.addStretch()
        self.focus_widget = self._play_button
        self._show_test_text()
        # Stop is only available while the voice is speaking.
        self._stop_timer = QTimer(self)
        self._stop_timer.setInterval(STOP_CHECK_MS)
        self._stop_timer.timeout.connect(self._update_stop_button)

    def _update_stop_button(self) -> None:
        speaking = self.tts_service.is_speaking()
        if self._stop_button.isEnabled() == speaking:
            return
        # A focused button that gets disabled would hand focus to the sidebar, which
        # switches page, so focus moves to Listen first.
        if not speaking and self._stop_button.hasFocus():
            self._play_button.setFocus()
        self._stop_button.setEnabled(speaking)

    def panel_width(self, page_width: int) -> int:
        return min(page_width, max(MIN_WIDTH, page_width // 3))

    def slide_in(self, voice: str | None = None) -> None:
        """Opens with `voice` picked, if it's an installed voice."""
        self._voice_combo.fill(list(enumerate(self._installed_voices(), start=1)))
        index = self._voice_combo.findData(voice) if voice else -1
        self._voice_combo.setCurrentIndex(max(index, 0) if self._voice_combo.count() else -1)
        self._play_button.setEnabled(self._voice_combo.count() > 0)
        self._update_stop_button()
        self._stop_timer.start()
        super().slide_in()

    def slide_out(self) -> None:
        self._stop_timer.stop()
        super().slide_out()

    def _update_speed_note(self) -> None:
        self._speed_note.setVisible(has_speed_limit(self._voice_combo.currentData()))

    def _show_test_text(self) -> None:
        self._text_edit.setPlainText(TEST_TEXTS[self._text_index])
        self._next_text_button.setText(f"Next Text ({self._text_index + 1}/{len(TEST_TEXTS)})")

    def _on_next_text(self) -> None:
        self._text_index = (self._text_index + 1) % len(TEST_TEXTS)
        self._show_test_text()

    def _on_stop(self) -> None:
        read_service.stop_reading(self.tts_service)
        self._indicator.stop()
        self._update_stop_button()

    def _close(self) -> None:
        self._on_stop()
        self.slide_out()

    def _on_play(self) -> None:
        voice = self._voice_combo.currentData()
        text = self._text_edit.toPlainText()
        if voice is not None and text.strip():
            read_service.speak_text(self.tts_service, text, voice, speed=round(self._speed.value()))
            self._indicator.watch()
            self._update_stop_button()

"""What shows next to a Listen button: a bouncing bar and "Generating..." while the voice
is being made (Piper takes a moment to start), and short messages like "Custom Voice
Saved!" that go away by themselves."""
from PySide6.QtCore import QTimer
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent
from PySide6.QtWidgets import QHBoxLayout, QLabel, QWidget

from services.speech.tts_service import TtsService
from ui.constants import SECONDARY_TEXT_STYLE
from ui.widgets.wait_bar import DOWNLOAD_BAR_FILLED, DOWNLOAD_BAR_SIZE, WaitBar

GENERATING_TEXT = "Generating..."
# How often it checks whether the voice is still being made.
CHECK_MS = 120
# How long a message stays up.
MESSAGE_MS = 1500


class GeneratingIndicator(QWidget):
    def __init__(self, tts_service: TtsService, parent: QWidget) -> None:
        super().__init__(parent)
        self.tts_service = tts_service
        self._was_generating = False
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        # Only shown while the voice is being made.
        self._bar = WaitBar(self, DOWNLOAD_BAR_SIZE, DOWNLOAD_BAR_FILLED)
        self._bar.hide()
        layout.addWidget(self._bar)
        self._label = QLabel(self)
        self._label.setStyleSheet(SECONDARY_TEXT_STYLE)
        layout.addWidget(self._label)
        self._check_timer = QTimer(self)
        self._check_timer.setInterval(CHECK_MS)
        self._check_timer.timeout.connect(self._check)
        self._message_timer = QTimer(self)
        self._message_timer.setSingleShot(True)
        self._message_timer.setInterval(MESSAGE_MS)
        self._message_timer.timeout.connect(self._clear_message)

    def watch(self) -> None:
        """Starts showing whether the voice is being made, until it has been said."""
        self._was_generating = False
        self._check_timer.start()
        self._check()

    def stop(self) -> None:
        self._check_timer.stop()
        self._bar.set_busy(False)
        self._bar.hide()
        if self._label.text() == GENERATING_TEXT:
            self._label.setText("")

    def flash(self, text: str) -> None:
        """Shows a short message for a moment, which Generating... takes over from."""
        self._label.setText(text)
        QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, text))
        self._message_timer.start()

    def _check(self) -> None:
        generating = self.tts_service.is_generating()
        self._bar.setVisible(generating)
        self._bar.set_busy(generating)
        if generating:
            self._label.setText(GENERATING_TEXT)
        elif self._label.text() == GENERATING_TEXT:
            self._label.setText("")
        if generating and not self._was_generating:
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, "Generating the voice"))
        self._was_generating = generating
        if not generating and not self.tts_service.is_speaking():
            self._check_timer.stop()

    def _clear_message(self) -> None:
        # Only a message: Generating... may have taken its place.
        if self._label.text() != GENERATING_TEXT:
            self._label.setText("")

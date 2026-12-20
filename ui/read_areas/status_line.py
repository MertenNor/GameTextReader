"""A line on Read Areas saying what the app is doing: Reading..., Translating..., Generating... It can also
show the same words on the screen, in a small bar that never takes the focus or the mouse (a game keeps both)."""
import time

from PySide6.QtCore import Qt, QTimer
from PySide6.QtWidgets import QLabel, QWidget

from services.system import status_service
from services.speech.tts_service import TtsService
from ui.widgets.banner import Banner

GENERATING_TEXT = "Generating..."
CHECK_MS = 150
# A word stays up at least this long, and this long after what it says is over, so a short job can still be seen.
MIN_SHOWN_SECONDS = 1.5
LINGER_SECONDS = 1.0
# Under the hotkeys on/off bar, which has the top.
SCREEN_BAR_TOP = 110
# Generating... is white on the dark bar (the line on the page keeps its amber).
BANNER_WHITE = "#ffffff"
COLORS = {"Reading...": "#1a5fb4", "Translating...": "#0b7a75", GENERATING_TEXT: "#b36200"}


class StatusLine(QLabel):
    def __init__(self, tts_service: TtsService, parent: QWidget | None = None) -> None:
        super().__init__("", parent)
        self.tts_service = tts_service
        self.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.setAccessibleName("What the app is doing")
        # Room for a line even while it's empty, so the page doesn't jump when text comes.
        self.setMinimumHeight(self.fontMetrics().height() + 6)
        self._on_screen = False
        self._shown_at = 0.0  # When the words showing now came up.
        self._last_active = 0.0  # The last look at which the work was still going on.
        self._banner = Banner()
        self._timer = QTimer(self)
        self._timer.setInterval(CHECK_MS)
        self._timer.timeout.connect(self._check)
        self._timer.start()

    def set_on_screen(self, enabled: bool) -> None:
        """Whether the words also show on the screen."""
        self._on_screen = enabled
        if not enabled:
            self._banner.hide()
        self._show(self.text())

    def _check(self) -> None:
        text = status_service.current()
        if not text and self.tts_service.is_generating():
            text = GENERATING_TEXT
        now = time.monotonic()
        if text:
            self._last_active = now
        if text != self.text():
            if not text and (now - self._shown_at < MIN_SHOWN_SECONDS or now - self._last_active < LINGER_SECONDS):
                return  # It is over, but the words stay a little longer.
            self._show(text)

    def _show(self, text: str) -> None:
        color = COLORS.get(text, "#1a5fb4")
        if text:
            self._shown_at = time.monotonic()
        self.setText(text)
        self.setStyleSheet(f"color: {color}; font-weight: bold;")
        if text and self._on_screen:
            self._banner.show_text(text, BANNER_WHITE if text == GENERATING_TEXT else color, SCREEN_BAR_TOP)
        else:
            self._banner.hide()

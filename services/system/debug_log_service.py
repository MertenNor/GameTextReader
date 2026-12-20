"""What the Debug Console shows: the app's recent log lines, and the last image
a read captured and the same image after image processing (what OCR got). No
Qt/UI code here: anything can add to it from any thread, and the console reads it.
"""
import logging
import sys
import threading
import time
from collections import deque

from PIL import Image

# How many recent lines are kept (the full log is also in the log file).
MAX_LINES = 2000


class DebugLog:
    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._lines: deque[str] = deque(maxlen=MAX_LINES)
        # Lines ever added, so a reader can tell which ones are new even
        # after old ones dropped off the front.
        self._total_lines = 0
        self._image: Image.Image | None = None
        # The same picture as it was captured, before image processing.
        self._original: Image.Image | None = None
        self._image_source = ""
        self._image_time = 0.0
        self._image_version = 0

    # -- log lines ------------------------------------------------------------------

    def add(self, text: str) -> None:
        with self._lock:
            for line in text.splitlines():
                if line.strip():
                    self._lines.append(line)
                    self._total_lines += 1

    def lines_since(self, seen_total: int) -> tuple[list[str], int, bool]:
        """Lines added after seen_total had been seen. Returns (lines, new
        total, whether everything earlier was cleared or dropped meanwhile,
        i.e. the reader should start over with just these lines)."""
        with self._lock:
            new_count = self._total_lines - seen_total
            restart = new_count < 0 or new_count > len(self._lines)
            lines = list(self._lines) if restart else list(self._lines)[len(self._lines) - new_count:]
            return lines, self._total_lines, restart

    def all_lines(self) -> list[str]:
        with self._lock:
            return list(self._lines)

    def all_text(self) -> str:
        with self._lock:
            return "\n".join(self._lines)

    def clear(self) -> None:
        with self._lock:
            self._lines.clear()
            self._total_lines = 0

    # -- the last processed image -------------------------------------------------------

    def record_image(self, source: str, image: Image.Image, original: Image.Image | None = None) -> None:
        """source: where it's from, e.g. an area's name. image is what OCR gets (after any
        image processing); original is the capture before that (the same when none was done)."""
        with self._lock:
            self._image = image
            self._original = original if original is not None else image
            self._image_source = source
            self._image_time = time.time()
            self._image_version += 1

    def last_image(self) -> tuple[Image.Image | None, str, float, int]:
        """(image after image processing, source, when, version); version changes with each new one."""
        with self._lock:
            return self._image, self._image_source, self._image_time, self._image_version

    def last_original(self) -> Image.Image | None:
        """The last image as it was captured, before image processing."""
        with self._lock:
            return self._original

    # -- collecting ---------------------------------------------------------------------

    def install(self) -> None:
        """Collect every logging message and everything printed. Call once,
        after logging is set up."""
        handler = _Handler(self)
        handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s", "%H:%M:%S"))
        logging.getLogger().addHandler(handler)
        sys.stdout = _Tee(sys.stdout, self)
        sys.stderr = _Tee(sys.stderr, self)


class _Handler(logging.Handler):
    def __init__(self, log: DebugLog) -> None:
        super().__init__()
        self._log = log

    def emit(self, record: logging.LogRecord) -> None:
        try:
            self._log.add(self.format(record))
        except Exception:  # noqa: BLE001 - logging must never raise
            pass


class _Tee:
    """Passes printed text on to where it was going, and keeps a copy."""

    def __init__(self, original, log: DebugLog) -> None:
        self._original = original
        self._log = log

    def write(self, text: str) -> int:
        self._log.add(text)
        if self._original is not None:
            return self._original.write(text)
        return len(text)

    def flush(self) -> None:
        if self._original is not None:
            self._original.flush()

    def __getattr__(self, name):
        if self._original is None:
            # Without a console there's nothing behind this; answer what libraries ask a stream.
            if name == "isatty":
                return lambda: False
            if name == "encoding":
                return "utf-8"
        return getattr(self._original, name)


# The one log the whole app shares.
debug_log = DebugLog()

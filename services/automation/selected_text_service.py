"""Gets the text that is selected in whatever program is in front, to be read like text from a picture. No Qt/UI
code here: the caller hands in a ClipboardAccess. The selection is copied with Ctrl+C (then Ctrl+Insert if that
brought nothing), and what was on the clipboard before is put back afterwards.

It only works with programs that take a copy key from other programs: one running as administrator ignores keys
sent by a program that is not, so then this app has to run as administrator too."""
import ctypes
import logging
import sys
import time
from typing import Protocol

import keyboard

# The "OCR engine" id of a Quick Read Area that reads the selected text instead of a picture, and its name.
SELECTED_TEXT = "selected_text"
LABEL = "Selected Text"
# How long to wait for the program to put the selection on the clipboard (once for each copy key), and how often to look.
WAIT_SECONDS = 0.5
POLL_SECONDS = 0.02
# How long to wait for the keys of the hotkey to be let go (a held Ctrl, Alt or Shift would change the copy key).
RELEASE_SECONDS = 0.6
MODIFIERS = ("ctrl", "alt", "shift", "windows")
COPY_KEYS = ("ctrl+c", "ctrl+insert")
# The clipboard changes this causes are not something to read out again (see just_grabbed).
_QUIET_SECONDS = 1.5
_last_grab = 0.0
_log = logging.getLogger(__name__)


class ClipboardAccess(Protocol):
    def save(self) -> object:
        """Everything on the clipboard now, to give back to restore()."""

    def restore(self, saved: object) -> None: ...

    def text(self) -> str: ...


def just_grabbed() -> bool:
    """Whether a selection was copied a moment ago (so that clipboard change is not new text to read)."""
    return time.monotonic() - _last_grab < _QUIET_SECONDS


def _sequence() -> int | None:
    """Windows counts every change of the clipboard; None where it can't be asked."""
    if sys.platform != "win32":
        return None
    try:
        return int(ctypes.windll.user32.GetClipboardSequenceNumber())
    except (AttributeError, OSError):
        return None


def _front_window_title() -> str:
    """The title of the window in front, for the log: when the selection is not copied, it says which program was asked."""
    if sys.platform != "win32":
        return ""
    try:
        user32 = ctypes.windll.user32
        handle = user32.GetForegroundWindow()
        buffer = ctypes.create_unicode_buffer(256)
        user32.GetWindowTextW(handle, buffer, 256)
        return buffer.value
    except (AttributeError, OSError):
        return ""


def _wait_for_hotkey_release() -> None:
    deadline = time.monotonic() + RELEASE_SECONDS
    while time.monotonic() < deadline and any(keyboard.is_pressed(key) for key in MODIFIERS):
        time.sleep(POLL_SECONDS)


def _copy_with(keys: str, clipboard: ClipboardAccess, before: int | None, old_text: str) -> str | None:
    """Sends a copy key and waits for the clipboard to change. The selected text, or None if nothing came."""
    keyboard.send(keys)
    deadline = time.monotonic() + WAIT_SECONDS
    while time.monotonic() < deadline:
        time.sleep(POLL_SECONDS)
        now = _sequence()
        if (now is not None and now != before) or (now is None and clipboard.text() != old_text):
            return clipboard.text()
    return None


def read_selection(clipboard: ClipboardAccess) -> str:
    """The text selected in the program in front, or "" when there is none (or it didn't answer in time)."""
    global _last_grab
    saved = clipboard.save()
    old_text = clipboard.text()
    _log.info("Selected text: asking the window in front (%s)", _front_window_title() or "unknown")
    before = _sequence()
    text = ""
    try:
        _wait_for_hotkey_release()
        for keys in COPY_KEYS:
            found = _copy_with(keys, clipboard, before, old_text)
            if found is not None:
                text = found
                break
        else:
            _log.warning(
                "Selected text: nothing was copied from %r. The program in front may have nothing selected, or may run as "
                "administrator (then this app has to as well).",
                _front_window_title(),
            )
        if text:
            clipboard.restore(saved)
    except Exception:  # noqa: BLE001 - whatever went wrong, the clipboard must be given back
        _log.warning("Couldn't copy the selected text", exc_info=True)
        clipboard.restore(saved)
    finally:
        _last_grab = time.monotonic()
    _log.info("Selected text: %d characters", len(text))
    return text

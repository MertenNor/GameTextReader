"""Keeps a layout that crashes the program from crashing it at every start. No Qt/UI code here: callers note a layout just
before they open it at start (`mark`), take the note away once the program has run fine for a while or closes normally
(`clear`), and ask at the next start whether the note is still there (`crashed_with`)."""
import logging
import os

from constants import APP_DOCUMENTS_DIR

# How long the program must run after opening the layout before the layout counts as harmless.
SAFE_AFTER_SECONDS = 20
_MARK_FILE = os.path.join(APP_DOCUMENTS_DIR, "layout_opening.txt")


def mark(path: str) -> None:
    try:
        os.makedirs(os.path.dirname(_MARK_FILE), exist_ok=True)
        with open(_MARK_FILE, "w", encoding="utf-8") as handle:
            handle.write(path)
    except OSError:
        logging.getLogger(__name__).debug("Couldn't note the layout being opened", exc_info=True)


def clear() -> None:
    try:
        os.remove(_MARK_FILE)
    except OSError:
        pass  # Not there.


def crashed_with(path: str) -> bool:
    """Whether the program closed unexpectedly the last time it opened this layout."""
    try:
        with open(_MARK_FILE, encoding="utf-8") as handle:
            noted = handle.read()
    except OSError:
        return False
    return os.path.normcase(os.path.abspath(noted)) == os.path.normcase(os.path.abspath(path))

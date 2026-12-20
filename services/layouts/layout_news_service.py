"""Which shared layouts are new since the Layout Browser was last looked at. No Qt/UI code here: the browser says which layouts it showed,
and later asks which ones in a new list it has not shown before. Kept in a small file in the data folder."""
import json
import logging
import os
from collections.abc import Iterable

from constants import APP_DOCUMENTS_DIR

SEEN_FILE = os.path.join(APP_DOCUMENTS_DIR, "layouts_seen.json")


def seen() -> set[str] | None:
    """The ids of the layouts shown the last time, or None when the browser was never looked at (then nothing is new: a first visit
    would only mark every layout)."""
    try:
        with open(SEEN_FILE, encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, ValueError):
        return None
    ids = data.get("ids") if isinstance(data, dict) else None
    return {str(item) for item in ids} if isinstance(ids, list) else None


def remember(ids: Iterable[str]) -> None:
    """Says these layouts have been shown."""
    try:
        os.makedirs(os.path.dirname(SEEN_FILE), exist_ok=True)
        with open(SEEN_FILE, "w", encoding="utf-8") as handle:
            json.dump({"ids": sorted({str(item) for item in ids})}, handle)
    except OSError:
        logging.getLogger(__name__).debug("Couldn't keep which layouts were seen", exc_info=True)


def new_among(current: Iterable[str], shown_before: set[str] | None) -> set[str]:
    """The ids in `current` that were not shown before. Nothing is new on a first visit."""
    if shown_before is None:
        return set()
    return {str(item) for item in current} - shown_before

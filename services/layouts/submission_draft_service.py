"""Drafts of a layout submission: what was typed in the Submit window (name, game, description and so on) saved to come back to later.
No Qt/UI code here: the window hands this service the fields as a dict and gets paths and plain data back.

A draft is one small JSON file in the "Submission Drafts" folder. It names the layout file it was made for, but does not hold the
layout itself, so a draft of a layout that was changed since still opens with the layout as it is now."""
import json
import logging
import os
import re
from datetime import datetime

from constants import SUBMISSION_DRAFTS_DIR

DRAFT_FOLDER = SUBMISSION_DRAFTS_DIR
DRAFT_FORMAT = "gametextreader-submission-draft"


def list_drafts() -> list[tuple[str, str]]:
    """The drafts, newest first, as (path, title) each. The title is the name typed in the draft (or what it was made for)."""
    found: list[tuple[float, str, str]] = []
    try:
        names = os.listdir(DRAFT_FOLDER)
    except OSError:
        return []
    for file_name in names:
        if not file_name.lower().endswith(".json"):
            continue
        path = os.path.join(DRAFT_FOLDER, file_name)
        fields = load_draft(path)
        if fields is None:
            continue
        title = str(fields.get("name") or "").strip() or os.path.splitext(os.path.basename(str(fields.get("layout") or "")))[0] or "Untitled"
        try:
            found.append((os.path.getmtime(path), path, title))
        except OSError:
            continue
    return [(path, title) for _stamp, path, title in sorted(found, reverse=True)]


def find_draft_named(name: str, exclude: str | None = None) -> str | None:
    """The path of a draft with this name (capital letters do not matter), other than the one at `exclude`; None when there is none."""
    wanted = " ".join((name or "").split()).casefold()
    if not wanted:
        return None
    other = os.path.normcase(os.path.abspath(exclude)) if exclude else None
    for path, title in list_drafts():
        if " ".join(title.split()).casefold() == wanted and os.path.normcase(os.path.abspath(path)) != other:
            return path
    return None


def load_draft(path: str) -> dict | None:
    """The fields of a draft, or None when the file is not a draft that this app wrote."""
    try:
        with open(path, encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, ValueError):
        return None
    if not isinstance(data, dict) or data.get("format") != DRAFT_FORMAT or not isinstance(data.get("fields"), dict):
        return None
    return data["fields"]


def saved_at(path: str) -> float | None:
    """When the draft at `path` was saved, as a time stamp (seconds), or None when the file does not say."""
    try:
        with open(path, encoding="utf-8") as handle:
            data = json.load(handle)
        return datetime.fromisoformat(str(data.get("saved"))).timestamp()
    except (OSError, ValueError, TypeError):
        return None


def save_draft(fields: dict, path: str | None = None) -> str:
    """Saves the fields as a draft and gives its path. With a `path` of a draft that is there, that draft is written over; with none,
    a new file is made, named after the draft's name (a number is added when that name is taken). Raises OSError."""
    if path is None:
        os.makedirs(DRAFT_FOLDER, exist_ok=True)
        base = re.sub(r"[^\w\- ]+", "", str(fields.get("name") or "")).strip() or "Draft"
        path, number = os.path.join(DRAFT_FOLDER, f"{base}.json"), 1
        while os.path.exists(path):
            number += 1
            path = os.path.join(DRAFT_FOLDER, f"{base} ({number}).json")
    data = {"format": DRAFT_FORMAT, "saved": datetime.now().isoformat(timespec="seconds"), "fields": fields}
    with open(path, "w", encoding="utf-8") as handle:
        json.dump(data, handle, indent=2, ensure_ascii=False)
    return path


def delete_draft(path: str) -> bool:
    """Deletes a draft. Only a file in the drafts folder is deleted. Returns whether it is gone."""
    folder = os.path.normcase(os.path.abspath(DRAFT_FOLDER))
    if os.path.normcase(os.path.abspath(os.path.dirname(path))) != folder:
        logging.getLogger(__name__).warning("Refused to delete %s: it is not in the drafts folder", path)
        return False
    try:
        os.remove(path)
    except FileNotFoundError:
        return True
    except OSError:
        logging.getLogger(__name__).warning("Couldn't delete the draft %s", path, exc_info=True)
        return False
    return True

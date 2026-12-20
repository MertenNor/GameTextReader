"""Moves files an earlier build kept in other places to where they are kept now. No Qt/UI code here: call
move_old_data_files() once when the app starts, before anything reads those files; it does nothing when there
is nothing to move."""
import glob
import json
import logging
import os
import shutil

from constants import (
    APP_DOCUMENTS_DIR,
    ICONS_DIR,
    OCR_MODELS_DIR,
    ONLINE_SERVICES_DIR,
    TRANSLATION_DIR,
    VOICE_FILES_DIR,
)

_log = logging.getLogger(__name__)

# Folders that were in the data folder and are in the add-ons folder now, with the add-ons they belong to.
_OLD_FOLDERS = {
    "icons": ICONS_DIR,
    "translation": TRANSLATION_DIR,
    "ocr_models": OCR_MODELS_DIR,
    "voices": VOICE_FILES_DIR,
}
# What the online services keep: the usage counts, the reading of pictures, and each voice service's voices.
_ONLINE_FILE_PATTERNS = ("online_ocr.json", "*_voices.json", "*_voices_catalog.json")
# The files that counted what was sent to the online services; nothing counts any more.
_USAGE_COUNT_FILES = ("google_usage.json", "online_usage.json")


def _move_file(old: str, new: str) -> None:
    """Moves a file, unless the new place already has one (then the old one is just dropped)."""
    try:
        if os.path.exists(new):
            os.remove(old)
            return
        os.makedirs(os.path.dirname(new), exist_ok=True)
        os.replace(old, new)
        _log.info("Moved %s to %s", old, new)
    except OSError:
        _log.warning("Couldn't move %s", old, exc_info=True)


def _move_folder(old: str, new: str) -> None:
    """Moves a folder. When the new place is already there, what is missing in it is moved over and the rest stays."""
    try:
        if not os.path.exists(new):
            os.makedirs(os.path.dirname(new), exist_ok=True)
            os.replace(old, new)
            _log.info("Moved %s to %s", old, new)
            return
        for name in os.listdir(old):
            source, target = os.path.join(old, name), os.path.join(new, name)
            if os.path.isdir(source) and os.path.isdir(target):
                _move_folder(source, target)
            elif not os.path.exists(target):
                shutil.move(source, target)
        if not os.listdir(old):
            os.rmdir(old)
    except OSError:
        _log.warning("Couldn't move %s", old, exc_info=True)


def _fix_mix_paths() -> None:
    """A custom voice made from an imported Kokoro mix remembers the mix file's place: the folder moved."""
    path = os.path.join(APP_DOCUMENTS_DIR, "voices.json")
    old_mixes = os.path.join(APP_DOCUMENTS_DIR, "voices", "kokoro_mixes")
    new_mixes = os.path.join(VOICE_FILES_DIR, "kokoro_mixes")
    try:
        with open(path, encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, ValueError):
        return
    changed = False
    for voice in data.get("custom_voices", []) if isinstance(data, dict) else []:
        mix = voice.get("mix_file") if isinstance(voice, dict) else None
        if isinstance(mix, str) and os.path.normcase(os.path.normpath(mix)).startswith(os.path.normcase(os.path.normpath(old_mixes))):
            voice["mix_file"] = os.path.join(new_mixes, os.path.basename(mix))
            changed = True
    if changed:
        try:
            with open(path, "w", encoding="utf-8") as handle:
                json.dump(data, handle, indent=2)
        except OSError:
            _log.warning("Couldn't update the places of the voice mixes", exc_info=True)


def fix_folder_name() -> None:
    """Gives the data folder its name with the right capital letters, when it is there with other ones. Windows finds it either
    way, so this is only about how it looks. Call it before anything has a file in the folder open, or it can't be renamed."""
    parent, wanted = os.path.split(os.path.normpath(APP_DOCUMENTS_DIR))
    try:
        for name in os.listdir(parent):
            if name != wanted and name.lower() == wanted.lower():
                os.rename(os.path.join(parent, name), os.path.join(parent, wanted))
    except OSError:
        pass  # Something has it open: it keeps the name it has until a later start.


def move_old_data_files() -> None:
    for old_name, new in _OLD_FOLDERS.items():
        old = os.path.join(APP_DOCUMENTS_DIR, old_name)
        if os.path.isdir(old) and os.path.normcase(os.path.abspath(old)) != os.path.normcase(os.path.abspath(new)):
            _move_folder(old, new)
            if old_name == "voices":
                _fix_mix_paths()
    for pattern in _ONLINE_FILE_PATTERNS:
        for old in glob.glob(os.path.join(APP_DOCUMENTS_DIR, pattern)):
            if os.path.isfile(old):
                _move_file(old, os.path.join(ONLINE_SERVICES_DIR, os.path.basename(old)))
    # The files that counted what was sent are not used any more.
    for name in _USAGE_COUNT_FILES:
        for folder in (APP_DOCUMENTS_DIR, ONLINE_SERVICES_DIR):
            try:
                os.remove(os.path.join(folder, name))
            except OSError:
                pass  # Not there.

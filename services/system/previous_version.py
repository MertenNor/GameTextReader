"""Takes over the files of the previous version, which kept them in the same data folder in other forms. No Qt/UI code here:
callers ask whether there are any (`found`), have them moved into a backup folder (`move_to_backup`), and may then have them
converted from there (`convert`). Nothing is ever deleted."""
import json
import logging
import os
import shutil
from dataclasses import dataclass, field

from constants import APP_DOCUMENTS_DIR, PREVIOUS_VERSION_DOCUMENTS_DIR
from services.automation.text_replacement_service import import_previous_version_rules
from services.layouts import layout_service
from services.ocr import ocr_service, tesseract_service
from services.system import app_settings_service

_log = logging.getLogger(__name__)

BACKUP_NAME = os.path.basename(PREVIOUS_VERSION_DOCUMENTS_DIR)
_SETTINGS_FILE = "gametextreader_settings.json"
# What only the previous version writes: one of these means its files are here.
_MARKERS = (_SETTINGS_FILE, "gamer_units.json", "auto_read_settings.json")
# Everything of its own, besides its layouts.
_ITEMS = (
    _SETTINGS_FILE, "auto_read_settings.json", "gamer_units.json", "gamer_units_case_sensitive.json", "gamer_units_regex.json",
    "window_sizes.json", "ai_voices", "tessdata", "sapi_presets", "Logs",
)
_PICTURES = "detection images"
# Folders under Layouts that this app makes: never looked in for old files.
_OWN_LAYOUT_FOLDERS = {"my layouts", "downloaded", "legacy", "originals", "submission drafts"}


@dataclass
class Result:
    backup: str
    layouts: int = 0  # How many layouts were converted.
    problems: list[str] = field(default_factory=list)  # What could not be moved or converted.
    notes: list[str] = field(default_factory=list)  # What a converted layout could not carry over.


def _read_json(path: str) -> dict:
    try:
        with open(path, encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, ValueError):
        return {}
    return data if isinstance(data, dict) else {}


def _old_layouts(folder: str) -> list[str]:
    """The previous version's layout files under Layouts, as paths from `folder`."""
    found = []
    for root, subfolders, files in os.walk(os.path.join(folder, "Layouts")):
        subfolders[:] = [name for name in subfolders if name.lower() not in _OWN_LAYOUT_FOLDERS and name.lower() != _PICTURES]
        for name in sorted(files):
            if name.lower().endswith(".json") and "auto_read_areas" in _read_json(os.path.join(root, name)):
                found.append(os.path.relpath(os.path.join(root, name), folder))
    return found


def found(folder: str = APP_DOCUMENTS_DIR) -> bool:
    """Whether there are files of the previous version to ask about. It is asked once: with a backup folder there, the person
    has answered, also when the previous version has made new files since. Old layouts alone only count before this app has
    saved any settings of its own, so one put in the folder later does not bring the question up."""
    backup = os.path.join(folder, BACKUP_NAME)
    if os.path.isdir(backup) and os.listdir(backup):
        return False
    if any(os.path.isfile(os.path.join(folder, name)) for name in _MARKERS):
        return True
    return not os.path.isfile(os.path.join(folder, "settings.json")) and bool(_old_layouts(folder))


def move_to_backup(folder: str = APP_DOCUMENTS_DIR) -> Result:
    """Moves the previous version's files into a backup folder inside the data folder."""
    backup, number = os.path.join(folder, BACKUP_NAME), 1
    while os.path.exists(backup):
        number += 1
        backup = os.path.join(folder, f"{BACKUP_NAME} {number}")
    result = Result(backup)
    pictures = os.path.join("Layouts", _PICTURES)
    for item in [*_old_layouts(folder), pictures, *_ITEMS]:
        source = os.path.join(folder, item)
        if not os.path.exists(source):
            continue
        target = os.path.join(backup, item)
        try:
            os.makedirs(os.path.dirname(target), exist_ok=True)
            os.rename(source, target)
        except OSError as error:
            _log.warning("Couldn't move %s to the backup", source, exc_info=True)
            result.problems.append(f"{item} could not be moved: {error.strerror or error}")
    return result


def convert(result: Result, folder: str = APP_DOCUMENTS_DIR) -> Result:
    """Makes this app's own layouts, settings and Tesseract languages from the files in the backup. Settings this app has
    saved already are left as they are."""
    backup = result.backup
    rules = [vars(rule) for rule in import_previous_version_rules(backup)]
    destination = os.path.join(folder, "Layouts", "My Layouts")
    for item in _old_layouts(backup):
        stem = os.path.splitext(os.path.basename(item))[0]
        try:
            snapshot, report = layout_service.load_layout(os.path.join(backup, item))
            if snapshot.text_replacement is not None and snapshot.text_replacement.get("rules") is None:
                snapshot.text_replacement["rules"] = rules
            os.makedirs(destination, exist_ok=True)
            target, number = os.path.join(destination, f"{stem}.json"), 1
            while os.path.exists(target):
                number += 1
                target = os.path.join(destination, f"{stem} ({number}).json")
            layout_service.save_native_layout(target, snapshot)
        except Exception as error:  # One layout that can't be converted must not stop the others.
            _log.warning("Couldn't convert %s", item, exc_info=True)
            result.problems.append(f"{stem} could not be converted: {error}")
            continue
        result.layouts += 1
        if report is not None:
            result.notes += [f"{stem}, {area}: the voice {voice} is not available" for area, voice in report.unmatched_voices]
            result.notes += [f"{stem}: {note}" for note in report.notes]
    _convert_settings(backup, folder, result)
    _copy_tesseract_languages(backup, folder, result)
    return result


def _convert_settings(backup: str, folder: str, result: Result) -> None:
    old = _read_json(os.path.join(backup, _SETTINGS_FILE))
    path = os.path.join(folder, "settings.json")
    if not old or os.path.exists(path):
        return
    settings = app_settings_service.AppSettings()
    for name in ("stop_hotkey", "pause_hotkey", "master_hotkey", "repeat_latest_hotkey", "edit_area_hotkey"):
        if isinstance(old.get(name), str) and old[name]:
            setattr(settings, name, layout_service.normalize_legacy_hotkey(old[name]))
    for old_name, name in (
        ("master_hotkey_sound_enabled", "master_sound"), ("master_hotkey_banner_enabled", "master_banner"),
        ("disable_hotkeys_on_window_open", "disable_hotkeys_in_windows"), ("auto_check_updates", "auto_check_app_updates"),
    ):
        if isinstance(old.get(old_name), bool):
            setattr(settings, name, old[old_name])
    engine = {"tesseract": ocr_service.TESSERACT_OCR, "rapidocr": ocr_service.RAPID_OCR, "paddleocr": ocr_service.RAPID_OCR}.get(
        str(old.get("ocr_backend", "")))
    # Tesseract is only taken over when it is there: choosing a missing one would have the app report its file as missing.
    own_path = str(old.get("custom_tesseract_path") or "")
    if own_path and not os.path.isfile(own_path):
        own_path = ""
    if engine == ocr_service.TESSERACT_OCR and not (own_path or tesseract_service.find_exe()):
        engine = None
    if engine:
        settings.ocr_engine = engine
    language = str(old.get("tesseract_language") or "").split(" ")[0]  # Saved as "eng (English)".
    if language:
        settings.ocr_languages = {ocr_service.TESSERACT_OCR: language}
    settings.tesseract_path = own_path
    try:
        app_settings_service.save_settings(settings, path)
    except OSError as error:
        result.problems.append(f"The settings could not be saved: {error}")


def _copy_tesseract_languages(backup: str, folder: str, result: Result) -> None:
    source = os.path.join(backup, "tessdata")
    target = os.path.join(folder, os.path.relpath(tesseract_service.PACKS_DIR, APP_DOCUMENTS_DIR))
    if not os.path.isdir(source):
        return
    for name in os.listdir(source):
        if not name.endswith(".traineddata") or os.path.exists(os.path.join(target, name)):
            continue
        try:
            os.makedirs(target, exist_ok=True)
            shutil.copy2(os.path.join(source, name), os.path.join(target, name))
        except OSError as error:
            result.problems.append(f"The Tesseract language {name} could not be copied: {error}")

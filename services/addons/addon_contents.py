"""What an add-on has on this computer, part by part, and deleting one part at a time. No Qt/UI code here: the
Uninstall window asks for the parts (slow: it counts files, so off the main thread) and for each delete.

An add-on is made of its program (and its model, for the ones that have one) and of what was downloaded for it
afterwards: language files, voices, OCR languages. The program is deleted with addon_service.remove; the rest
is kept by this app in other folders, and stays behind when the add-on is uninstalled, so it is listed here too."""
import logging
import os
import shutil
from dataclasses import dataclass

from services.addons import addon_service
from services.ocr import ocr_language_packs
from services.speech import kokoro_service, piper_service
from services.translation import translation_service
from services.speech.voice_library_service import KOKORO, PIPER, voice_library

PROGRAM_KEY = "program"
OLD_KEY = "old"

# The headings the parts are grouped under.
PROGRAM_GROUP = "The add-on"
LEFTOVER_GROUP = "Left behind by an update"
LANGUAGES_GROUP = "Language files"
VOICES_GROUP = "Voices"
OCR_LANGUAGES_GROUP = "OCR languages"

_log = logging.getLogger(__name__)


@dataclass(frozen=True)
class Part:
    # What delete() is given back.
    key: str
    group: str
    name: str
    size: int
    # Asked before it is deleted ("" for nothing).
    warning: str = ""


def folder_size(path: str) -> int:
    """How many bytes a file or folder takes up. Slow for a big folder."""
    if os.path.isfile(path):
        return os.path.getsize(path)
    total = 0
    for here, _folders, files in os.walk(path):
        for name in files:
            try:
                total += os.path.getsize(os.path.join(here, name))
            except OSError:
                _log.debug("Couldn't size %s", name)
    return total


def _engine_of(addon_id: str) -> str | None:
    """The translator an add-on is, if it is one."""
    return next((engine for engine, addon in translation_service.ENGINE_ADDONS.items() if addon == addon_id), None)


def _left_over_folders(addon_id: str) -> list[str]:
    """Folders an update left next to the add-on's own (the old copy, or a half-made new one)."""
    base = addon_service.folder(addon_id)
    return [base + suffix for suffix in (".old", ".installing") if os.path.isdir(base + suffix)]


def _downloaded_pairs(addon_id: str) -> list:
    engine = _engine_of(addon_id)
    return [pair for pair in translation_service.pairs(engine) if translation_service.is_downloaded(pair)] if engine else []


def _piper_keys(addon_id: str) -> list[str]:
    return piper_service.installed_keys() if addon_id == "piper" else []


def _kokoro_keys(addon_id: str) -> list[str]:
    return kokoro_service.voice_keys() if addon_id == "kokoro" else []


def _rapid_packs(addon_id: str) -> list:
    if addon_id != "rapidocr":
        return []
    return [pack for pack in ocr_language_packs.packs(ocr_language_packs.RAPID_OCR) if pack.state == ocr_language_packs.INSTALLED]


def has_leftovers(addon_id: str) -> bool:
    """Quick: whether anything but the program is on this computer for the add-on (language files, voices, an old
    copy). Used to keep the Uninstall button there after the add-on itself has been uninstalled."""
    return bool(
        _left_over_folders(addon_id)
        or _downloaded_pairs(addon_id)
        or _piper_keys(addon_id)
        or _kokoro_keys(addon_id)
        or _rapid_packs(addon_id)
    )


def _custom_voices_warning(engine: str, key: str) -> str:
    made = [
        voice.name
        for voice in voice_library.custom_voices
        if voice.engine == engine and (voice.base == key or voice.blend_with == key)
    ]
    return f"Custom voices made from it stop working: {', '.join(made)}." if made else ""


def parts(addon_id: str) -> list[Part]:
    """Everything the add-on has, in the order it is shown. Slow: it counts the files."""
    addon = addon_service.source(addon_id)
    found: list[Part] = []
    version = addon_service.installed_version(addon_id)
    if version is not None:
        label = f"{addon.name}, {version}" if addon.variants or addon.python_packages else addon.name
        found.append(
            Part(
                PROGRAM_KEY,
                PROGRAM_GROUP,
                label,
                folder_size(addon_service.folder(addon_id)),
                "This uninstalls the add-on. The language files and voices below are kept unless you delete them too.",
            )
        )
    for path in _left_over_folders(addon_id):
        found.append(Part(f"{OLD_KEY}:{os.path.basename(path)}", LEFTOVER_GROUP, "Old copy of the add-on", folder_size(path)))
    for pair in _downloaded_pairs(addon_id):
        found.append(
            Part(
                f"pair:{pair.code}",
                LANGUAGES_GROUP,
                f"{pair.from_name} to {pair.to_name}",
                folder_size(translation_service.pair_folder(pair)),
            )
        )
    for key in _piper_keys(addon_id):
        name, country, quality = piper_service.columns_for_key(key)
        name, quality = name.capitalize(), quality.removeprefix("Quality: ")
        base = os.path.join(piper_service.VOICES_DIR, key + ".onnx")
        size = folder_size(base) + folder_size(base + ".json")
        found.append(
            Part(f"piper:{key}", VOICES_GROUP, f"{name}, {country}, {quality}", size, _custom_voices_warning(PIPER, key))
        )
    voices_folder = kokoro_service.voices_folder()
    for key in _kokoro_keys(addon_id):
        name, country, gender = kokoro_service.columns_for_key(key)
        gender = gender.removeprefix("Gender: ")
        size = folder_size(os.path.join(voices_folder, key + ".bin")) if voices_folder else 0
        found.append(
            Part(f"kokoro:{key}", VOICES_GROUP, f"{name}, {country}, {gender}", size, _custom_voices_warning(KOKORO, key))
        )
    for pack in _rapid_packs(addon_id):
        found.append(
            Part(
                f"pack:{pack.id}",
                OCR_LANGUAGES_GROUP,
                pack.name,
                ocr_language_packs.known_size(ocr_language_packs.RAPID_OCR, pack) or 0,
            )
        )
    return found


def delete(addon_id: str, key: str) -> bool:
    """Deletes one part. False when some of it has to wait until the app is closed (the program, while its
    libraries are loaded); True when it is gone. Raises OSError with a readable message."""
    kind, _, name = key.partition(":")
    if key == PROGRAM_KEY:
        return addon_service.remove(addon_id)
    if kind == OLD_KEY:
        path = next((p for p in _left_over_folders(addon_id) if os.path.basename(p) == name), None)
        if path is None:
            return True
        shutil.rmtree(path, ignore_errors=True)
        if os.path.isdir(path):
            addon_service.delete_what_can_be_deleted(path)
            return False
        return True
    if kind == "pair":
        pair = next((p for p in _downloaded_pairs(addon_id) if p.code == name), None)
        if pair is not None:
            translation_service.remove(pair)
    elif kind == "piper":
        piper_service.delete_voice(name)
    elif kind == "kokoro":
        kokoro_service.delete_voice(name)
    elif kind == "pack":
        ocr_language_packs.remove(ocr_language_packs.RAPID_OCR, name)
    else:
        raise ValueError(f"Not a part of an add-on: {key}")
    return True

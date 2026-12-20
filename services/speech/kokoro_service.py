"""Kokoro speech: the voices it has, the ones downloaded, and speaking with them
through the Kokoro add-on. No Qt/UI code here: callers ask for the list of voices
or a download (slow: off the main thread), and hand synthesize() text and a voice.

Kokoro itself is the "kokoro" add-on (see addon_service): its libraries run
inside this app, and its model sits in the add-on's model folder. Its voices are
small files, downloaded one by one into the "voices" folder next to the model.
"""
import hashlib
import json
import logging
import os
import re
import threading
import urllib.error
import urllib.request
from collections.abc import Callable
from dataclasses import dataclass

import numpy as np

from constants import VOICE_FILES_DIR
from services.addons import addon_service
from services.speech import kokoro_files, voice_news
from services.system import web
from services.speech.piper_service import VoiceUpdates

KOKORO_ADDON_ID = "kokoro"
# Added before a Kokoro voice's name wherever voices are listed, so they're
# told apart from Windows and Piper voices.
VOICE_PREFIX = "[Kokoro] "

# Kokoro's read speed runs from half to double the normal speed, and no further.
SPEED_MIN_PERCENT = 50
SPEED_MAX_PERCENT = 200

# The pause after a sentence, in seconds (Kokoro's own, when it speaks several at once).
SENTENCE_PAUSE = 0.25

_VOICES_FOLDER = "voices"
_VOICE_SUFFIX = ".bin"

# Where imported voice mixes (.npy files) are kept.
MIXES_DIR = os.path.join(VOICE_FILES_DIR, "kokoro_mixes")
# A Kokoro voice is a table of 510 styles, one for each length of text, of 256 numbers.
_STYLE_SHAPE = (510, 1, 256)
PITCH_MIN = -12.0
PITCH_MAX = 12.0

# The first letter of a voice's key says which language it speaks:
# (country, language it's listed under, language code Kokoro is told). Japanese voices
# are left out: reading kanji needs libraries this add-on doesn't have. Chinese is spoken
# with the pronunciation tables the add-on has, which are simpler than Kokoro was taught.
_LANGUAGES = {
    "a": ("United States", "English", "en-us"),
    "b": ("Great Britain", "English", "en-gb"),
    "e": ("Spain", "Spanish", "es"),
    "f": ("France", "French", "fr-fr"),
    "h": ("India", "Hindi", "hi"),
    "i": ("Italy", "Italian", "it"),
    "p": ("Brazil", "Portuguese", "pt-br"),
    "z": ("China", "Chinese", "cmn"),
}
_GENDERS = {"f": "Female", "m": "Male"}

_lock = threading.Lock()
# Only one load at a time: a second thread that wants it waits and then finds it loaded.
_load_lock = threading.Lock()
# The loaded engine, and what it was loaded with: (model file, voices it has).
_engine: tuple[tuple[str, tuple[str, ...]], object] | None = None
# The voice keys found in the voices folder: (folder, its modified time, keys).
_keys_cache: tuple[str, float, list[str]] | None = None


@dataclass(frozen=True)
class VoiceMix:
    """A Kokoro voice as it's spoken: one voice, or a blend of two, or an imported mix,
    with a pitch. A plain voice is just its key (a string) wherever one is asked for."""

    key: str = ""
    # A second voice mixed in, and how much of it, in percent (0 is only the first).
    blend_with: str = ""
    blend: float = 0.0
    # An imported mix's file, used instead of the voices, and the language letter it speaks.
    mix_file: str = ""
    language: str = ""
    # Semitones up (+) or down (-), 0 for none.
    pitch: float = 0.0


@dataclass(frozen=True)
class CatalogVoice:
    key: str
    name: str
    # Like "English (United States)".
    language_name: str
    # Shown in the list where Piper shows its quality: the voice's gender.
    quality: str
    size: int


# -- the add-on ------------------------------------------------------------------------


def is_installed() -> bool:
    return addon_service.installed_version(KOKORO_ADDON_ID) is not None


def _model_folder() -> str | None:
    return addon_service.model_folder(KOKORO_ADDON_ID)


def _model_file() -> str | None:
    folder = _model_folder()
    if folder is None:
        return None
    models = sorted(name for name in os.listdir(folder) if name.endswith(".onnx"))
    return os.path.join(folder, models[0]) if models else None


def voices_folder() -> str | None:
    """Where the downloaded voices are kept, or None while the add-on isn't installed."""
    folder = _model_folder()
    return os.path.join(folder, _VOICES_FOLDER) if folder is not None else None


def unload() -> None:
    """Lets go of the loaded engine, when the add-on has been removed."""
    global _engine
    with _lock:
        _engine = None


# -- the voices ------------------------------------------------------------------------


def label_for_key(key: str) -> str:
    """How a voice is shown in lists: "[Kokoro] Sarah (United States, Female)"."""
    name, country, _ = columns_for_key(key)
    return f"{VOICE_PREFIX}{name} ({country}, {_GENDERS.get(key[1:2], '')})"


def columns_for_key(key: str) -> tuple[str, str, str]:
    """A voice as it's listed in its own tab, in three parts: ("Sarah", "United States",
    "Gender: Female")."""
    country = _LANGUAGES.get(key[:1], ("", "", ""))[0]
    gender = _GENDERS.get(key[1:2], "")
    name = key[3:].replace("_", " ").title()
    return name, country, f"Gender: {gender}"


# Voices found online by the last update check that the app doesn't have pinned (new ones, and ones that
# changed): {key: [size, sha256]}, as the voice list on Hugging Face gives them.
EXTRA_PATH = os.path.join(VOICE_FILES_DIR, "kokoro_extra_voices.json")
_TREE_URL = "https://huggingface.co/api/models/onnx-community/Kokoro-82M-v1.0-ONNX/tree/main/voices"
# Downloaded voices with a newer file online, as found by the last check.
_voices_with_updates: set[str] = set()


def _read_extra() -> dict[str, tuple[int, str]]:
    try:
        with open(EXTRA_PATH, encoding="utf-8") as handle:
            data = json.load(handle)
        return {
            key: (int(size), str(sha))
            for key, (size, sha) in data.items()
            if key[:1] in _LANGUAGES and key[2:3] == "_" and os.path.basename(key) == key
        }
    except (OSError, ValueError, TypeError):
        return {}


def known_voices() -> list[tuple[str, int, str]]:
    """Every voice this app can download as (key, size, sha256): the ones pinned in this app, with the newer or
    extra ones the last update check found online in place of (or beside) them."""
    found = {key: (size, sha) for key, size, sha in kokoro_files.VOICES}
    found.update(_read_extra())
    return [(key, size, sha) for key, (size, sha) in sorted(found.items())]


def voices_with_updates() -> set[str]:
    return set(_voices_with_updates)


def _local_sha256(key: str) -> str | None:
    folder = voices_folder()
    if folder is None:
        return None
    try:
        with open(os.path.join(folder, key + _VOICE_SUFFIX), "rb") as handle:
            return hashlib.sha256(handle.read()).hexdigest()
    except OSError:
        return None


def check_for_voice_updates() -> VoiceUpdates:
    """Slow: asks Hugging Face for the voice list and compares it with the voices this app knows and the ones
    downloaded. What it finds (new voices, changed files) is kept and offered in Download or Add Voices. Raises OSError
    with a readable message."""
    request = urllib.request.Request(_TREE_URL, headers={"User-Agent": web.USER_AGENT})
    try:
        with web.urlopen(request, timeout=30) as response:
            entries = json.load(response)
    except (urllib.error.URLError, TimeoutError, ValueError) as error:
        raise OSError(f"Couldn't get the list of voices{web.explain(error)}. Check your internet connection and try again.") from error
    online: dict[str, tuple[int, str]] = {}
    for entry in entries:
        name = os.path.basename(str(entry.get("path", "")))
        key = name[: -len(_VOICE_SUFFIX)]
        sha = (entry.get("lfs") or {}).get("oid")
        if name.endswith(_VOICE_SUFFIX) and key[:1] in _LANGUAGES and key[2:3] == "_" and sha:
            online[key] = (int(entry.get("size") or 0), str(sha))
    before = {key for key, _, _ in known_voices()}
    pinned = {key: (size, sha) for key, size, sha in kokoro_files.VOICES}
    extra = {key: value for key, value in online.items() if pinned.get(key) != value}
    os.makedirs(os.path.dirname(EXTRA_PATH), exist_ok=True)
    with open(EXTRA_PATH, "w", encoding="utf-8") as handle:
        json.dump({key: list(value) for key, value in extra.items()}, handle)
    new_keys = sorted(key for key in online if key not in before)
    changed = tuple(
        key for key in voice_keys() if key in online and _local_sha256(key) not in (None, online[key][1])
    )
    _voices_with_updates.clear()
    _voices_with_updates.update(changed)
    voice_news.record("kokoro", new_keys)
    names = []
    for key in new_keys:
        name, country, gender = columns_for_key(key)
        names.append(f"{name}, {country}, {gender.removeprefix('Gender: ')}")
    return VoiceUpdates(len(new_keys), tuple(names), changed)


def catalog() -> list[CatalogVoice]:
    """The voices Kokoro offers that this app can speak: the ones pinned in this app and any the last update check
    found online. Quick, needs no internet."""
    voices = []
    for key, size, _ in known_voices():
        country, language, _code = _LANGUAGES[key[:1]]
        voices.append(
            CatalogVoice(
                key=key,
                name=key[3:].replace("_", " ").title(),
                language_name=f"{language} ({country})",
                quality=_GENDERS.get(key[1:2], ""),
                size=size,
            )
        )
    return voices


def voice_keys() -> list[str]:
    """The keys of the voices that are downloaded, sorted by their names. Empty while
    the add-on isn't installed."""
    global _keys_cache
    folder = voices_folder()
    if folder is None:
        return []
    try:
        modified = os.path.getmtime(folder)
        found = [name[: -len(_VOICE_SUFFIX)] for name in os.listdir(folder) if name.endswith(_VOICE_SUFFIX)]
    except OSError:
        logging.getLogger(__name__).debug("Ignored an error (kokoro_service.py line 172)", exc_info=True)
        return []
    if _keys_cache is not None and _keys_cache[:2] == (folder, modified):
        return list(_keys_cache[2])
    keys = sorted((key for key in found if key[:1] in _LANGUAGES), key=lambda key: label_for_key(key).lower())
    _keys_cache = (folder, modified, keys)
    return list(keys)


def key_for_label(label: str) -> str | None:
    return next((key for key in voice_keys() if label_for_key(key) == label), None)


def languages() -> list[tuple[str, str]]:
    """The languages a voice can speak, as (letter, "English (United States)") pairs."""
    return [(letter, f"{language} ({country})") for letter, (country, language, _code) in _LANGUAGES.items()]


# -- imported voice mixes ------------------------------------------------------------------


def import_mix(source: str, name: str) -> str:
    """Checks a .npy file of a Kokoro voice mix and keeps a copy in the app's own folder.
    Returns the copy's path. Raises ValueError with a readable message."""
    try:
        data = np.load(source, allow_pickle=False)
    except (OSError, ValueError) as error:
        raise ValueError("That isn't a voice mix file (.npy).") from error
    if not isinstance(data, np.ndarray) or data.dtype.kind not in "fiu":
        raise ValueError("That file doesn't hold a voice mix.")
    if data.size != int(np.prod(_STYLE_SHAPE)):
        raise ValueError(
            f"A Kokoro voice mix has 510 by 256 numbers. This file has {' by '.join(str(n) for n in data.shape)}."
        )
    style = data.astype(np.float32).reshape(_STYLE_SHAPE)
    if not np.isfinite(style).all():
        raise ValueError("That voice mix has numbers that aren't valid.")
    os.makedirs(MIXES_DIR, exist_ok=True)
    base = re.sub(r"[^A-Za-z0-9_-]+", "_", name).strip("_") or "mix"
    path = os.path.join(MIXES_DIR, base + ".npy")
    number = 1
    while os.path.exists(path):
        number += 1
        path = os.path.join(MIXES_DIR, f"{base}_{number}.npy")
    np.save(path, style)
    return path


def delete_mix_file(path: str) -> None:
    """Deletes an imported mix's file, but only one of those kept in the mixes folder."""
    if path and os.path.dirname(os.path.abspath(path)) == os.path.abspath(MIXES_DIR) and os.path.exists(path):
        try:
            os.remove(path)
        except OSError:
            logging.getLogger(__name__).debug("Ignored an error (kokoro_service.py line 225)", exc_info=True)
            pass


def install_voice(
    voice: CatalogVoice,
    on_progress: Callable[[float], None],
    is_cancelled: Callable[[], bool],
) -> None:
    """Slow. The voice's file is checked against the checksum pinned in this app and only
    kept if it matches. Raises addon_service.Cancelled, or OSError / ValueError with a
    readable message."""
    folder = voices_folder()
    if folder is None:
        raise OSError("Kokoro isn't installed. Get it in Add-ons.")
    expected = next((item for item in known_voices() if item[0] == voice.key), None)
    if expected is None:
        raise ValueError(f"Not a Kokoro voice: {voice.key}")
    os.makedirs(folder, exist_ok=True)
    final = os.path.join(folder, voice.key + _VOICE_SUFFIX)
    partial = final + ".part"
    try:
        addon_service.download_file(
            addon_service.source(KOKORO_ADDON_ID).data_url + f"voices/{voice.key}{_VOICE_SUFFIX}",
            partial,
            expected[1],
            expected[2],
            on_progress,
            is_cancelled,
        )
        os.replace(partial, final)
    finally:
        if os.path.exists(partial):
            os.remove(partial)


def delete_voice(key: str) -> None:
    folder = voices_folder()
    if folder is None or os.path.basename(key) != key or not key:
        return
    path = os.path.join(folder, key + _VOICE_SUFFIX)
    if os.path.exists(path):
        os.remove(path)


# -- speaking --------------------------------------------------------------------------


def _voices_archive(folder: str, keys: list[str]) -> str:
    """The voices as the Kokoro library wants them, in one file, made from the small ones.
    Its name says which voices are in it, so a new set makes a new file."""
    name = hashlib.sha1(",".join(keys).encode()).hexdigest()[:10]
    archive = os.path.join(folder, f"voices-{name}.npz")
    if not os.path.exists(archive):
        voices = {
            key: np.fromfile(os.path.join(folder, key + _VOICE_SUFFIX), dtype=np.float32).reshape(-1, 1, 256)
            for key in keys
        }
        with open(archive + ".part", "wb") as handle:
            np.savez(handle, **voices)
        os.replace(archive + ".part", archive)
        for other in os.listdir(folder):  # Files for sets of voices that aren't there any more.
            if other.startswith("voices-") and other.endswith(".npz") and other != os.path.basename(archive):
                try:
                    os.remove(os.path.join(folder, other))
                except OSError:
                    logging.getLogger(__name__).debug("Ignored an error (kokoro_service.py line 290)", exc_info=True)
                    pass  # Still open in the engine: it goes next time.
    return archive


def _load_engine():
    """The loaded Kokoro engine, with the voices that are downloaded. Loading takes a
    moment, so it's kept until the voices change. Raises RuntimeError with a readable
    message."""
    global _engine
    if not is_installed():
        raise RuntimeError("Kokoro isn't installed. Get it in Add-ons.")
    model = _model_file()
    folder = voices_folder()
    if model is None or folder is None:
        raise RuntimeError("Kokoro's model file is missing. Install it again in Add-ons.")
    keys = voice_keys()
    signature = (model, tuple(keys))
    with _lock:
        if _engine is not None and _engine[0] == signature:
            return _engine[1]
    with _load_lock:
        with _lock:
            if _engine is not None and _engine[0] == signature:
                return _engine[1]
        from kokoro_onnx import Kokoro  # Heavy to import, so only once Kokoro is first used.

        try:
            engine = Kokoro(model, _voices_archive(folder, keys))
        except Exception as error:  # noqa: BLE001 - a bad or half-downloaded model file
            raise RuntimeError("Kokoro couldn't be loaded. Try installing it again in Add-ons.") from error
        with _lock:
            _engine = (signature, engine)
    return engine


def prepare(voice: "str | VoiceMix") -> None:
    """Slow. Loads Kokoro and speaks one word with the voice to warm it up (the first
    speech takes a few seconds longer than the rest), so the first real read isn't slow.
    Whatever goes wrong is left for the real read to report."""
    try:
        synthesize("Hello.", voice, 100)
    except RuntimeError:
        pass


def _style(engine, voice: VoiceMix) -> np.ndarray:
    """The voice's style table: an imported mix, one voice, or two blended. Raises
    RuntimeError if a voice isn't downloaded."""
    if voice.mix_file:
        try:
            return np.load(voice.mix_file, allow_pickle=False).astype(np.float32).reshape(_STYLE_SHAPE)
        except (OSError, ValueError) as error:
            raise RuntimeError("This voice mix's file couldn't be read.") from error
    try:
        first = np.asarray(engine.get_voice_style(voice.key), dtype=np.float32)
        if not voice.blend_with or voice.blend <= 0:
            return first
        second = np.asarray(engine.get_voice_style(voice.blend_with), dtype=np.float32)
    except KeyError as error:
        raise RuntimeError("A voice this one is made from isn't downloaded. Download it in Voice Manager.") from error
    share = max(0.0, min(100.0, voice.blend)) / 100
    return ((1 - share) * first + share * second).astype(np.float32)


def synthesize(
    text: str,
    voice: "str | VoiceMix",
    speed: int,
    is_cancelled: Callable[[], bool] | None = None,
) -> tuple[np.ndarray, int] | None:
    """The text spoken, as 16-bit mono samples and their sample rate. Slow. voice is a
    voice's key, or a VoiceMix. Returns None if is_cancelled turned True first. Raises
    RuntimeError with a readable message if Kokoro can't speak."""
    mix = voice if isinstance(voice, VoiceMix) else VoiceMix(key=voice)
    engine = _load_engine()
    if is_cancelled is not None and is_cancelled():
        return None
    language = _LANGUAGES.get(mix.language or mix.key[:1])
    if language is None:
        raise RuntimeError("This Kokoro voice can't be used.")
    percent = max(SPEED_MIN_PERCENT, min(SPEED_MAX_PERCENT, speed))
    # A pitch change is made by playing the sound faster or slower, which also changes
    # how long it takes, so Kokoro is asked for that much more or less time up front and
    # the result comes out the right length (as far as its own speed limits allow).
    pitch_ratio = 2 ** (max(PITCH_MIN, min(PITCH_MAX, mix.pitch)) / 12)
    kokoro_speed = max(SPEED_MIN_PERCENT / 100, min(SPEED_MAX_PERCENT / 100, percent / 100 / pitch_ratio))
    plain = not (mix.mix_file or mix.blend_with)
    try:
        style = mix.key if plain else _style(engine, mix)
        with _lock:
            samples, sample_rate = engine.create(text, voice=style, speed=kokoro_speed, lang=language[2])
    except RuntimeError:
        raise
    except Exception as error:  # noqa: BLE001 - whatever Kokoro or its speech data raised
        logging.exception("Kokoro couldn't speak")
        raise RuntimeError("Kokoro couldn't speak this text.") from error
    if samples.size == 0:
        return None
    if pitch_ratio != 1.0 and samples.size > 1:
        positions = np.arange(0, samples.size - 1, pitch_ratio)
        samples = np.interp(positions, np.arange(samples.size), samples).astype(np.float32)
    return (np.clip(samples, -1.0, 1.0) * 32767).astype(np.int16), int(sample_rate)

"""Piper speech: the voices available to download, the ones downloaded, and
speaking with them through the Piper add-on. No Qt/UI code here: callers ask
for the catalog or a download (slow: off the main thread), and hand speak()
text and a voice.

Piper itself is the "piper" add-on (see addon_service), whose libraries run
inside this app; a voice is a pair of files (the model and its settings) kept
in VOICES_DIR.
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
from services.speech import voice_news
from services.system import web

PIPER_ADDON_ID = "piper"

# Added before a Piper voice's name wherever voices are listed, so they're
# told apart from Windows voices.
VOICE_PREFIX = "[Piper] "

VOICES_DIR = os.path.join(VOICE_FILES_DIR, "piper")
CATALOG_PATH = os.path.join(VOICE_FILES_DIR, "piper_catalog.json")
_CATALOG_URL = "https://huggingface.co/rhasspy/piper-voices/resolve/main/voices.json"
_FILES_URL = "https://huggingface.co/rhasspy/piper-voices/resolve/main/"

_MODEL_SUFFIX = ".onnx"
_SETTINGS_SUFFIX = ".onnx.json"
_DOWNLOAD_CHUNK = 64 * 1024

# Country names the catalog writes out in full, as they're shown instead.
_SHORT_COUNTRY_NAMES = {"Democratic Republic of the Congo": "Congo"}

# Piper's own defaults for the three voice settings.
DEFAULT_NOISE_SCALE = 0.667
DEFAULT_NOISE_W = 0.8
DEFAULT_SENTENCE_SILENCE = 0.2
PITCH_MIN = -12.0
PITCH_MAX = 12.0


@dataclass(frozen=True)
class VoiceSettings:
    """A Piper voice and how it's spoken."""

    key: str
    noise_scale: float = DEFAULT_NOISE_SCALE
    noise_w: float = DEFAULT_NOISE_W
    sentence_silence: float = DEFAULT_SENTENCE_SILENCE
    # Semitones up (+) or down (-), 0 for none.
    pitch: float = 0.0
    # Which of a multi-speaker voice's speakers talks (0 is the first; single-speaker voices ignore it).
    speaker: int = 0


@dataclass(frozen=True)
class CatalogVoice:
    key: str
    name: str
    language_code: str
    # Like "English (United States)".
    language_name: str
    quality: str
    # (path, size in bytes, md5) of the voice's model and its settings file.
    files: tuple[tuple[str, int, str], ...]

    @property
    def size(self) -> int:
        return sum(size for _, size, _ in self.files)


# -- names -----------------------------------------------------------------------------


# The country each voice's language code is for, as shown in lists.
_COUNTRY_BY_CODE = {
    "ar_JO": "Jordan", "bg_BG": "Bulgaria", "bn_BD": "Bangladesh", "ca_ES": "Spain", "cs_CZ": "Czech Republic",
    "cy_GB": "Great Britain", "da_DK": "Denmark", "de_DE": "Germany", "el_GR": "Greece", "en_GB": "Great Britain",
    "en_US": "United States", "es_AR": "Argentina", "es_ES": "Spain", "es_MX": "Mexico", "et_EE": "Estonia",
    "eu_ES": "Spain", "fa_IR": "Iran", "fi_FI": "Finland", "fr_FR": "France", "he_IL": "Israel", "hi_IN": "India",
    "hu_HU": "Hungary", "hy_AM": "Armenia", "id_ID": "Indonesia", "is_IS": "Iceland", "it_IT": "Italy",
    "ja_JP": "Japan", "ka_GE": "Georgia", "kk_KZ": "Kazakhstan", "ko_KR": "South Korea", "ku_TR": "Turkey",
    "lb_LU": "Luxembourg", "lt_LT": "Lithuania", "lv_LV": "Latvia", "ml_IN": "India", "mr_IN": "India",
    "ne_NP": "Nepal", "nl_BE": "Belgium", "nl_NL": "Netherlands", "no_NO": "Norway", "pl_PL": "Poland",
    "pt_BR": "Brazil", "pt_PT": "Portugal", "ro_RO": "Romania", "ru_RU": "Russia", "sk_SK": "Slovakia",
    "sl_SI": "Slovenia", "sq_AL": "Albania", "sr_RS": "Serbia", "sv_SE": "Sweden", "sw_CD": "Congo",
    "te_IN": "India", "th_TH": "Thailand", "tr_TR": "Turkey", "uk_UA": "Ukraine", "ur_PK": "Pakistan",
    "vi_VN": "Vietnam", "zh_CN": "China",
}
_OLD_LABEL = re.compile(r"^\[Piper\] (?P<name>.+) \((?P<quality>[a-z_]+), (?P<code>[a-z]{2}_[A-Z]{2})\)$")


def label_for_key(key: str) -> str:
    """How a voice is shown in lists: "[Piper] amy (United States, medium)"."""
    code, name, quality = split_key(key)
    return f"{VOICE_PREFIX}{name} ({_COUNTRY_BY_CODE.get(code, code)}, {quality})"


def quality_name(quality: str) -> str:
    """A voice's quality as it's shown: Piper's "x_low" reads "extra low"."""
    return "extra low" if quality == "x_low" else quality


def columns_for_key(key: str) -> tuple[str, str, str]:
    """A voice as it's listed in its own tab, in three parts: ("amy", "United States",
    "Quality: medium")."""
    code, name, quality = split_key(key)
    return name, _COUNTRY_BY_CODE.get(code, code), f"Quality: {quality_name(quality)}"


def upgrade_label(label: str) -> str:
    """A voice name saved when voices were named "[Piper] amy (medium, en_US)", as
    it's named now. Anything else comes back as it was."""
    match = _OLD_LABEL.match(label)
    if match is None:
        return label
    return label_for_key(f"{match['code']}-{match['name']}-{match['quality']}")


def split_key(key: str) -> tuple[str, str, str]:
    """A voice key like "en_US-amy-medium" as (language code, name, quality)."""
    parts = key.split("-")
    if len(parts) < 3:
        return "", key, ""
    return parts[0], "-".join(parts[1:-1]), parts[-1]


# -- the add-on ------------------------------------------------------------------------


def is_installed() -> bool:
    return addon_service.installed_version(PIPER_ADDON_ID) is not None


def unload() -> None:
    """Lets go of the loaded voices, when the add-on has been removed."""
    with _voices_lock:
        _loaded.clear()


# -- voices: the catalog and what's downloaded -----------------------------------------------


def catalog(refresh: bool = False) -> list[CatalogVoice]:
    """The voices Piper offers. Slow when it has to ask the internet (the
    first time, or when refresh is True); otherwise read from the copy kept
    from last time. Raises OSError with a readable message."""
    data = None if refresh else _read_json(CATALOG_PATH)
    if data is None:
        try:
            data = _fetch_catalog()
        except OSError:
            data = _read_json(CATALOG_PATH)
            if data is None:
                raise
    return _parse_catalog(data)


def _fetch_catalog() -> dict:
    """Asks the internet for the voice list and keeps a copy. Raises OSError with a
    readable message."""
    request = urllib.request.Request(_CATALOG_URL, headers={"User-Agent": web.USER_AGENT})
    try:
        with web.urlopen(request, timeout=30) as response:
            raw = response.read()
        data = json.loads(raw)
    except (urllib.error.URLError, TimeoutError, ValueError) as error:
        raise OSError(f"Couldn't get the list of voices{web.explain(error)}. Check your internet connection and try again.") from error
    os.makedirs(os.path.dirname(CATALOG_PATH), exist_ok=True)
    with open(CATALOG_PATH, "wb") as handle:
        handle.write(raw)
    return data


@dataclass(frozen=True)
class VoiceUpdates:
    # Voices in the list now that weren't in the copy kept from last time.
    new_voices: int
    # The new voices by name, like "Amy, United States, medium", in the order of the list.
    new_names: tuple[str, ...]
    # Downloaded voices whose files have changed since they were downloaded.
    changed_keys: tuple[str, ...]


# Downloaded voices with a newer version out, as found by the last check.
_voices_with_updates: set[str] = set()


def voices_with_updates() -> set[str]:
    return set(_voices_with_updates)


def check_for_voice_updates() -> VoiceUpdates:
    """Slow: asks the internet for the voice list and compares it with the voices
    that are downloaded. Raises OSError with a readable message."""
    before = _read_json(CATALOG_PATH)
    voices = _parse_catalog(_fetch_catalog())
    new_keys = set() if before is None else {voice.key for voice in voices} - set(before)
    new_voices = len(new_keys)
    new_names = tuple(
        f"{name.capitalize()}, {country}, {quality.removeprefix('Quality: ')}"
        for name, country, quality in (columns_for_key(voice.key) for voice in voices if voice.key in new_keys)
    )
    downloaded = set(installed_keys())
    changed = tuple(
        voice.key for voice in voices if voice.key in downloaded and not _files_match(voice)
    )
    _voices_with_updates.clear()
    _voices_with_updates.update(changed)
    voice_news.record("piper", [voice.key for voice in voices if voice.key in new_keys])
    return VoiceUpdates(new_voices, new_names, changed)


def _files_match(voice: CatalogVoice) -> bool:
    """Whether the downloaded files are the ones the list describes. A file that
    isn't there counts as matching: there's nothing to update."""
    for path, _, md5 in voice.files:
        local = os.path.join(VOICES_DIR, os.path.basename(path))
        digest = hashlib.md5()
        try:
            with open(local, "rb") as handle:
                while chunk := handle.read(_DOWNLOAD_CHUNK):
                    digest.update(chunk)
        except OSError:
            return True
        if digest.hexdigest().lower() != md5.lower():
            return False
    return True


def _parse_catalog(data: dict) -> list[CatalogVoice]:
    voices = []
    for key, entry in data.items():
        try:
            language = entry["language"]
            files = tuple(
                (path, int(info["size_bytes"]), info["md5_digest"])
                for path, info in entry["files"].items()
                if path.endswith((_MODEL_SUFFIX, _SETTINGS_SUFFIX))
            )
            voices.append(
                CatalogVoice(
                    key=key,
                    name=entry["name"],
                    language_code=language["code"],
                    language_name=_language_name(language),
                    quality=entry["quality"],
                    files=files,
                )
            )
        except (KeyError, TypeError, ValueError):
            logging.getLogger(__name__).debug("Ignored an error (piper_service.py line 258)", exc_info=True)
            continue  # An entry in a shape this app doesn't know is skipped.
    return voices


def _language_name(language: dict) -> str:
    country = language["country_english"]
    return f"{language['name_english']} ({_SHORT_COUNTRY_NAMES.get(country, country)})"


def installed_keys() -> list[str]:
    """The keys of the voices that are downloaded, sorted by name."""
    try:
        names = os.listdir(VOICES_DIR)
    except OSError:
        logging.getLogger(__name__).debug("Ignored an error (piper_service.py line 272)", exc_info=True)
        return []
    keys = [
        name[: -len(_MODEL_SUFFIX)]
        for name in names
        if name.endswith(_MODEL_SUFFIX) and name + ".json" in names
    ]
    return sorted(keys, key=lambda key: label_for_key(key).lower())


def install_voice(
    voice: CatalogVoice,
    on_progress: Callable[[float], None],
    is_cancelled: Callable[[], bool],
) -> None:
    """Slow. Each file is checked against the catalog's checksum and only
    kept if it matches. Raises addon_service.Cancelled, or OSError / ValueError
    with a readable message."""
    os.makedirs(VOICES_DIR, exist_ok=True)
    total = voice.size or 1
    done = 0
    partials = []
    try:
        for path, _, md5 in voice.files:
            final_path = os.path.join(VOICES_DIR, os.path.basename(path))
            partial_path = final_path + ".part"
            partials.append((partial_path, final_path))
            request = urllib.request.Request(_FILES_URL + path, headers={"User-Agent": web.USER_AGENT})
            digest = hashlib.md5()
            try:
                with web.urlopen(request, timeout=30) as response, open(partial_path, "wb") as handle:
                    while chunk := response.read(_DOWNLOAD_CHUNK):
                        if is_cancelled():
                            raise addon_service.Cancelled
                        handle.write(chunk)
                        digest.update(chunk)
                        done += len(chunk)
                        on_progress(min(done / total, 1.0))
            except (urllib.error.URLError, TimeoutError) as error:
                raise OSError(f"The download stopped{web.explain(error)}. Check your internet connection and try again.") from error
            if digest.hexdigest().lower() != md5.lower():
                raise ValueError("The downloaded file didn't match its checksum, so it wasn't kept.")
        # Only once everything has arrived and checked out.
        for partial_path, final_path in partials:
            os.replace(partial_path, final_path)
        _voices_with_updates.discard(voice.key)
    finally:
        for partial_path, _ in partials:
            if os.path.exists(partial_path):
                os.remove(partial_path)


def _model_path(key: str) -> str:
    """Where a voice's model file is. A key naming a place outside VOICES_DIR is refused."""
    if os.path.basename(key) != key or not key:
        raise ValueError(f"Not a voice name: {key}")
    return os.path.join(VOICES_DIR, key + _MODEL_SUFFIX)


def delete_voice(key: str) -> None:
    model = _model_path(key)
    forget_voice(key)
    _voices_with_updates.discard(key)
    for path in (model, model + ".json"):
        if os.path.exists(path):
            os.remove(path)


def _read_json(path: str):
    try:
        with open(path, encoding="utf-8") as handle:
            return json.load(handle)
    except (OSError, ValueError):
        logging.getLogger(__name__).debug("Ignored an error (piper_service.py line 344)", exc_info=True)
        return None


# -- speaking ------------------------------------------------------------------------------


_voices_lock = threading.Lock()
# Only one voice loads at a time (the others wait and then find it loaded), and Piper's
# speech-making (its espeak library) isn't safe to run twice at once.
_load_lock = threading.Lock()
_synth_lock = threading.Lock()
# The last few voices used, kept loaded so the next read with one starts at once (the
# one used longest ago goes when there are more).
_MAX_LOADED = 3
_loaded: "dict[str, object]" = {}


def _load_voice(key: str):
    """The loaded Piper voice for a key. Loading takes a moment, so the last one used
    is kept. Raises RuntimeError with a readable message if it isn't downloaded."""
    if not is_installed():
        raise RuntimeError("Piper isn't installed. Get it in Add-ons.")
    model = _model_path(key)
    with _voices_lock:
        if key in _loaded:
            _loaded[key] = _loaded.pop(key)  # Used just now: last in line to be let go.
            return _loaded[key]
    if not os.path.exists(model) or not os.path.exists(model + ".json"):
        raise RuntimeError("This Piper voice isn't downloaded. Get it in Voice Manager.")
    with _load_lock:
        with _voices_lock:
            if key in _loaded:  # Another thread loaded it while this one waited.
                _loaded[key] = _loaded.pop(key)
                return _loaded[key]
        from piper import PiperVoice  # Heavy to import, so only once Piper is first used.

        try:
            voice = PiperVoice.load(model)
        except Exception as error:  # noqa: BLE001 - a bad or half-downloaded model file
            raise RuntimeError("This Piper voice couldn't be loaded. Try downloading it again.") from error
        with _voices_lock:
            _loaded[key] = voice
            while len(_loaded) > _MAX_LOADED:
                del _loaded[next(iter(_loaded))]
    return voice


def speakers(key: str) -> list[tuple[int, str]]:
    """(number, name) of each speaker of a downloaded voice, in number order. Empty for a voice with one speaker."""
    data = _read_json(_model_path(key) + ".json")
    if not isinstance(data, dict) or int(data.get("num_speakers") or 1) < 2:
        return []
    names = data.get("speaker_id_map") or {}
    by_number = {int(number): str(name) for name, number in names.items() if isinstance(number, int)}
    return [(number, by_number.get(number, "")) for number in range(int(data["num_speakers"]))]


def prepare(key: str) -> None:
    """Slow. Loads a voice and speaks one word with it to warm it up, so the first real
    read with it isn't slow. Whatever goes wrong is left for the real read to report."""
    try:
        synthesize("Hello.", VoiceSettings(key), 100)
    except RuntimeError:
        pass


def forget_voice(key: str) -> None:
    """Let go of a voice's loaded copy (before its files are deleted)."""
    with _voices_lock:
        _loaded.pop(key, None)


def synthesize(
    text: str,
    voice: VoiceSettings,
    speed: int,
    is_cancelled: Callable[[], bool] | None = None,
) -> tuple[np.ndarray, int] | None:
    """The text spoken, as 16-bit mono samples and their sample rate. Slow.
    Returns None if is_cancelled turned True along the way. Raises
    RuntimeError with a readable message if Piper can't speak."""
    piper_voice = _load_voice(voice.key)
    from piper import SynthesisConfig

    # Piper's length scale is how long the speech takes, so a higher read speed is a
    # smaller scale. A pitch change is made by playing the sound faster or slower,
    # which also changes how long it takes, so Piper is asked for that much more or
    # less time up front and the result comes out the right length.
    pitch_ratio = 2 ** (max(PITCH_MIN, min(PITCH_MAX, voice.pitch)) / 12)
    config = SynthesisConfig(
        length_scale=(100 / max(speed, 1)) * pitch_ratio,
        noise_scale=voice.noise_scale,
        noise_w_scale=voice.noise_w,
        speaker_id=voice.speaker if voice.speaker > 0 else None,
    )
    pieces: list[np.ndarray] = []
    sample_rate = 22050
    try:
        # Piper hands back one sentence at a time.
        with _synth_lock:
            for chunk in piper_voice.synthesize(text.replace("\r", " ").replace("\n", " "), config):
                if is_cancelled is not None and is_cancelled():
                    return None
                sample_rate = chunk.sample_rate
                if pieces and voice.sentence_silence > 0:
                    pieces.append(np.zeros(int(sample_rate * voice.sentence_silence), dtype=np.int16))
                pieces.append(np.frombuffer(chunk.audio_int16_bytes, dtype=np.int16))
    except Exception as error:  # noqa: BLE001 - whatever Piper or its speech data raised
        logging.exception("Piper couldn't speak")
        raise RuntimeError("Piper couldn't speak this text.") from error
    if not pieces:
        return None
    samples = np.concatenate(pieces)
    if pitch_ratio != 1.0 and samples.size > 1:
        positions = np.arange(0, samples.size - 1, pitch_ratio)
        samples = np.interp(positions, np.arange(samples.size), samples).astype(np.int16)
    return samples, sample_rate



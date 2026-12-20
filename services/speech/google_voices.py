"""Google's voices (Google Cloud Text-to-Speech): online voices, spoken with the same key as Google
Translate. No Qt/UI code here: callers list the voices, add some to My Voices, and ask for a text to
be spoken as samples to play. The text you speak is sent to Google.

Google lists several hundred voices. The list is fetched once and kept on this computer. A voice
"added" is one the user wants in My Voices, so it shows in the voice dropdowns.
"""
import base64
import json
import logging
import os
import time
import urllib.error
import urllib.request
from collections.abc import Callable
from dataclasses import dataclass

import numpy as np

from constants import ONLINE_SERVICES_DIR
from services.system import web
from services.translation import google_languages, translation_service
from services.speech.windows_voices import samples_from_wav

ID = "google"
LABEL = "Google"
VOICE_PREFIX = "[Google] "
_API = "https://texttospeech.googleapis.com/v1/"
_CATALOG_FILE = os.path.join(ONLINE_SERVICES_DIR, "google_voices_catalog.json")
_STATE_FILE = os.path.join(ONLINE_SERVICES_DIR, "google_voices.json")
# The list of voices is fetched again when it's older than this.
_CATALOG_MAX_AGE_SECONDS = 30 * 24 * 3600
# Google takes 5,000 bytes a request; text is sent in parts well under that.
_MAX_PART_CHARACTERS = 1200
# Google's own limits for how fast a voice speaks.
_RATE_RANGE = (0.25, 4.0)
SENTENCE_PAUSE = 0.1

log = logging.getLogger(__name__)

_REGIONS = {
    "US": "United States", "GB": "United Kingdom", "AU": "Australia", "IN": "India", "CA": "Canada",
    "FR": "France", "DE": "Germany", "ES": "Spain", "MX": "Mexico", "BR": "Brazil", "PT": "Portugal",
    "IT": "Italy", "NL": "Netherlands", "BE": "Belgium", "JP": "Japan", "KR": "South Korea", "CN": "China",
    "TW": "Taiwan", "HK": "Hong Kong", "RU": "Russia", "SE": "Sweden", "NO": "Norway", "DK": "Denmark",
    "FI": "Finland", "PL": "Poland", "TR": "Turkey", "AR": "Argentina", "CO": "Colombia", "CL": "Chile",
    "PE": "Peru", "VE": "Venezuela", "ZA": "South Africa", "IE": "Ireland", "NZ": "New Zealand",
    "SG": "Singapore", "PH": "Philippines", "ID": "Indonesia", "TH": "Thailand", "VN": "Vietnam",
    "UA": "Ukraine", "CZ": "Czechia", "SK": "Slovakia", "HU": "Hungary", "RO": "Romania", "BG": "Bulgaria",
    "GR": "Greece", "IL": "Israel", "SA": "Saudi Arabia", "EG": "Egypt", "AE": "United Arab Emirates",
    "PK": "Pakistan", "BD": "Bangladesh", "LK": "Sri Lanka", "NP": "Nepal", "KE": "Kenya", "NG": "Nigeria",
}
# Google's own language codes that this app names differently, or doesn't have.
_LANGUAGE_NAMES = {
    "cmn": "Mandarin Chinese", "yue": "Cantonese", "nb": "Norwegian", "no": "Norwegian",
    "fil": "Filipino", "ar": "Arabic", "zh": "Chinese", "iw": "Hebrew", "ml": "Malayalam", "kn": "Kannada",
}
_GENDERS = {"FEMALE": "Female", "MALE": "Male", "NEUTRAL": "Neutral"}


@dataclass(frozen=True)
class GoogleVoice:
    """One of Google's voices. key is its name, like "en-US-Neural2-C"."""

    key: str
    language_code: str
    gender: str
    kind: str

    @property
    def name(self) -> str:
        """What the voice is called to the user: "Neural2 C", without the language code in front."""
        return display_name(self.key)

    @property
    def language_name(self) -> str:
        base, _, region = self.language_code.partition("-")
        language = _LANGUAGE_NAMES.get(base) or next((name for code, name, _ in google_languages.LANGUAGES if code == base), base)
        return f"{language} ({_REGIONS.get(region, region)})" if region else language

    @property
    def quality(self) -> str:
        """What the Type column says: the kind of voice and its gender."""
        return f"{self.kind}, {self.gender}" if self.gender else self.kind

    size = 0  # Nothing to download: they speak over the internet.


def display_name(key: str) -> str:
    """A voice's name without the codes: "en-US-Neural2-C" is "Neural2 C", and
    "en-US-Chirp3-HD-Achernar" is "Chirp 3 HD Achernar"."""
    parts = key.split("-", 2)
    rest = parts[2] if len(parts) == 3 else key
    words = ["WaveNet" if word.lower() == "wavenet" else "Chirp 3" if word.lower() == "chirp3" else word for word in rest.split("-")]
    return " ".join(words)


def _kind_of(name: str) -> str:
    """The kind of voice from its name: "en-US-Neural2-C" is Neural2, "en-US-Chirp3-HD-Achernar" is Chirp 3 HD."""
    parts = name.split("-")[2:]
    if not parts:
        return "Other"
    first = parts[0]
    if first.lower() == "wavenet":
        return "WaveNet"
    if first.lower().startswith("chirp"):
        return "Chirp 3 HD" if first.lower() == "chirp3" else "Chirp HD" if first.lower() == "chirp" else first
    return first


# -- on or off, and the voices added ------------------------------------------------------


def _read_state() -> dict:
    try:
        with open(_STATE_FILE, encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, ValueError):
        logging.getLogger(__name__).debug("Ignored an error (google_voices.py line 117)", exc_info=True)
        return {}
    return data if isinstance(data, dict) else {}


def _write_state(state: dict) -> None:
    os.makedirs(os.path.dirname(_STATE_FILE), exist_ok=True)
    with open(_STATE_FILE, "w", encoding="utf-8") as handle:
        json.dump(state, handle)


def is_installed() -> bool:
    """Whether Google voices are enabled and there is a key to use them with."""
    return bool(_read_state().get("enabled")) and translation_service.google_key() is not None


def enable() -> None:
    state = _read_state()
    state["enabled"] = True
    _write_state(state)


def disable() -> None:
    """Disabled. The voices added stay listed, for when it's enabled again."""
    state = _read_state()
    state["enabled"] = False
    _write_state(state)


def added_keys() -> list[str]:
    return [str(key) for key in _read_state().get("added", [])]


def add_voice(key: str) -> None:
    state = _read_state()
    added = [str(item) for item in state.get("added", [])]
    if key not in added:
        added.append(key)
    state["added"] = added
    _write_state(state)


def remove_voice(key: str, *_unused) -> None:
    state = _read_state()
    state["added"] = [str(item) for item in state.get("added", []) if item != key]
    _write_state(state)


# -- the voices ---------------------------------------------------------------------------------


def _request(path: str, key: str, body: dict | None = None) -> dict:
    # The key goes in a header, not the address, so it's never in a log line or an error message.
    headers = {"X-goog-api-key": key, "User-Agent": web.USER_AGENT}
    data = None
    if body is not None:
        data = json.dumps(body).encode("utf-8")
        headers["Content-Type"] = "application/json"
    request = urllib.request.Request(_API + path, data=data, headers=headers)
    try:
        with web.urlopen(request, timeout=30) as response:
            return json.load(response)
    except urllib.error.HTTPError as error:
        raise OSError(_error_text(error)) from error
    except (urllib.error.URLError, TimeoutError) as error:
        raise OSError(f"Couldn't reach Google{web.explain(error)}. Check your internet connection.") from error
    except ValueError as error:
        raise OSError("Google's answer wasn't what was expected.") from error


def _error_text(error: urllib.error.HTTPError) -> str:
    try:
        message = json.load(error)["error"]["message"]
    except (ValueError, KeyError, TypeError, OSError):
        message = ""
    if error.code == 400 and "key" in message.lower():
        return "Google says the key isn't valid. Check that all of it was copied."
    if error.code == 403:
        return (
            "Google refused the key. Check that the Cloud Text-to-Speech API is turned on, that billing is "
            f"set up, and that the key is allowed to use it. Google said: {message or 'no reason given'}"
        )
    if error.code == 429:
        return "Google says there were too many requests. Try again in a moment."
    return f"Google voices: {message or f'error {error.code}'}"


def test_key(key: str) -> str:
    """Slow. Asks Google for its list of voices with this key, to see that the key works for
    voices: how many voices there are. Raises OSError with a readable message."""
    voices = _parse(_request("voices", key.strip()))
    return f"{len(voices)} voices"


def _parse(data: dict) -> list[GoogleVoice]:
    voices = []
    for item in data.get("voices", []):
        try:
            name = str(item["name"])
            code = str(item["languageCodes"][0])
        except (KeyError, IndexError, TypeError):
            logging.getLogger(__name__).debug("Ignored an error (google_voices.py line 217)", exc_info=True)
            continue
        voices.append(GoogleVoice(name, code, _GENDERS.get(str(item.get("ssmlGender", "")), ""), _kind_of(name)))
    return sorted(voices, key=lambda voice: (voice.language_name, voice.kind, voice.key))


def catalog() -> list[GoogleVoice]:
    """Every voice Google has. Slow the first time (and when the kept list is old), which asks
    Google. Raises OSError with a readable message when that isn't possible."""
    try:
        age = time.time() - os.path.getmtime(_CATALOG_FILE)
        with open(_CATALOG_FILE, encoding="utf-8") as handle:
            kept = _parse(json.load(handle))
        if kept and age < _CATALOG_MAX_AGE_SECONDS:
            return kept
    except (OSError, ValueError):
        kept = []
    key = translation_service.google_key()
    if key is None:
        if kept:
            return kept
        raise OSError("Google voices have no key set up.")
    try:
        data = _request("voices", key)
    except OSError:
        if kept:
            return kept  # Offline: the list from before will do.
        raise
    os.makedirs(os.path.dirname(_CATALOG_FILE), exist_ok=True)
    with open(_CATALOG_FILE, "w", encoding="utf-8") as handle:
        json.dump(data, handle)
    return _parse(data)


# The kept list of voices, parsed once and parsed again only when its file changes (it is asked for once per voice).
_kept_cache: tuple[tuple[int, int], dict[str, GoogleVoice]] | None = None


def _kept_voices() -> dict[str, GoogleVoice]:
    global _kept_cache
    try:
        stamp = os.stat(_CATALOG_FILE)
        signature = (stamp.st_mtime_ns, stamp.st_size)
        if _kept_cache is not None and _kept_cache[0] == signature:
            return _kept_cache[1]
        with open(_CATALOG_FILE, encoding="utf-8") as handle:
            voices = {voice.key: voice for voice in _parse(json.load(handle))}
        _kept_cache = (signature, voices)
        return voices
    except (OSError, ValueError):
        logging.getLogger(__name__).debug("Ignored an error (google_voices.py line 255)", exc_info=True)
        return {}


def label_for_key(key: str) -> str:
    """The name a voice has in My Voices and the dropdowns: "[Google] en-US-Neural2-C (Neural2, Female)"."""
    voice = _kept_voices().get(key)
    return f"{VOICE_PREFIX}{key} ({voice.quality})" if voice else f"{VOICE_PREFIX}{key}"


def key_for_label(label: str) -> str | None:
    if not label.startswith(VOICE_PREFIX):
        return None
    return label.removeprefix(VOICE_PREFIX).partition(" (")[0] or None


def columns_for_key(key: str) -> tuple[str, str, str]:
    """A voice's name, its language and its type, for the columns of a list."""
    voice = _kept_voices().get(key)
    if voice is None:
        return display_name(key), "", ""
    return voice.name, voice.language_name, f"Type: {voice.quality}"


def voices_for_added() -> list[str]:
    return [label_for_key(key) for key in added_keys()]


# -- speaking ----------------------------------------------------------------------------------


def split_for_service(text: str, limit: int) -> list[str]:
    """The text in parts of at most `limit` characters: whole, or cut at spaces when longer."""
    if len(text) <= limit:
        return [text]
    parts, current = [], ""
    for word in text.split(" "):
        if current and len(current) + len(word) + 1 > limit:
            parts.append(current)
            current = word
        else:
            current = f"{current} {word}".strip()
    return parts + ([current] if current else [])


def _parts(text: str) -> list[str]:
    """The text in parts Google will take."""
    return split_for_service(text, _MAX_PART_CHARACTERS)


def language_name_of(code: str) -> str:
    """A language like "en-GB" in words: "English (United Kingdom)"."""
    return GoogleVoice("", code, "", "").language_name


def synthesize(
    text: str,
    voice: str,
    speed: int,
    is_cancelled: Callable[[], bool] | None = None,
) -> tuple[np.ndarray, int] | None:
    """The text spoken, as 16-bit mono samples and their sample rate. Slow, and over the internet.
    voice is a voice's key. Returns None if is_cancelled turned True first. Raises RuntimeError with
    a readable message when Google can't speak."""
    key = translation_service.google_key()
    if key is None:
        raise RuntimeError("Google voices have no key set up.")
    known = _kept_voices().get(voice)
    code = known.language_code if known else "-".join(voice.split("-")[:2])
    rate = max(_RATE_RANGE[0], min(_RATE_RANGE[1], speed / 100))
    pieces: list[np.ndarray] = []
    sample_rate = 0
    for part in _parts(text):
        if is_cancelled is not None and is_cancelled():
            return None
        body = {
            "input": {"text": part},
            "voice": {"languageCode": code, "name": voice},
            "audioConfig": {"audioEncoding": "LINEAR16", "speakingRate": rate},
        }
        try:
            answer = _request("text:synthesize", key, body)
            wav = base64.b64decode(answer["audioContent"])
        except OSError as error:
            raise RuntimeError(str(error)) from error
        except (KeyError, ValueError) as error:
            raise RuntimeError("Google's answer wasn't what was expected.") from error
        decoded = samples_from_wav(wav)
        if decoded is None:
            continue
        samples, sample_rate = decoded
        pieces.append(samples)
    if not pieces:
        return None
    return (np.concatenate(pieces) if len(pieces) > 1 else pieces[0]), sample_rate

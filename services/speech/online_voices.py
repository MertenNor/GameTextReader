"""The online voice engines: voices that speak over the internet, with the user's own key. Google's
(services/speech/google_voices.py) was the first; this adds OpenAI's, Microsoft Azure Speech and ElevenLabs,
and lists them all in ENGINES so the rest of the app treats every one the same way. No Qt/UI code here:
callers list the voices, add some to My Voices, and ask for a text to be spoken as samples to play. The
text you speak is sent to the service.

Every engine, Google's module and these classes alike, has the same names: ID, LABEL, VOICE_PREFIX,
SENTENCE_PAUSE, is_installed, enable, disable, added_keys, add_voice, remove_voice, catalog, label_for_key,
key_for_label, columns_for_key, voices_for_added, test_key and synthesize.
"""
import json
import logging
import os
import time
import urllib.error
import urllib.request
from collections.abc import Callable
from dataclasses import asdict, dataclass
from xml.sax.saxutils import escape

import numpy as np

from constants import ONLINE_SERVICES_DIR
from services.speech import google_voices
from services.system import web
from services.translation import ai_translators
from services.translation import online_translators as keys
from services.speech.windows_voices import samples_from_wav

log = logging.getLogger(__name__)

_CATALOG_MAX_AGE_SECONDS = 30 * 24 * 3600
# What one request carries, in characters, well under what the services take.
_MAX_PART_CHARACTERS = 1200
_TIMEOUT_SECONDS = 45


@dataclass(frozen=True)
class OnlineVoice:
    """One voice of an online engine. key is what the engine knows it by."""

    key: str
    display: str
    language: str
    gender: str
    kind: str

    @property
    def name(self) -> str:
        return self.display

    @property
    def language_name(self) -> str:
        return self.language

    @property
    def quality(self) -> str:
        """What the Type column says: the kind of voice and its gender."""
        return f"{self.kind}, {self.gender}" if self.gender else self.kind

    size = 0  # Nothing to download: they speak over the internet.


class OnlineVoiceEngine:
    """What the online engines share: being on or off, the voices added, the list of voices kept on
    this computer, and speaking a text in parts. What differs is in _fetch, _speak and test_key."""

    ID = ""
    LABEL = ""
    VOICE_PREFIX = ""
    SENTENCE_PAUSE = 0.1
    # Which key it uses (see online_translators).
    SERVICE = ""
    # Whether it also needs a region (Azure's).
    NEEDS_REGION = False

    # -- on or off, and the voices added ------------------------------------------------------

    @property
    def _state_file(self) -> str:
        return os.path.join(ONLINE_SERVICES_DIR, f"{self.ID}_voices.json")

    @property
    def _catalog_file(self) -> str:
        return os.path.join(ONLINE_SERVICES_DIR, f"{self.ID}_voices_catalog.json")

    def _state(self) -> dict:
        try:
            with open(self._state_file, encoding="utf-8") as handle:
                data = json.load(handle)
        except (OSError, ValueError):
            logging.getLogger(__name__).debug("Ignored an error (online_voices.py line 90)", exc_info=True)
            return {}
        return data if isinstance(data, dict) else {}

    def _write_state(self, state: dict) -> None:
        os.makedirs(os.path.dirname(self._state_file), exist_ok=True)
        with open(self._state_file, "w", encoding="utf-8") as handle:
            json.dump(state, handle)

    def is_installed(self) -> bool:
        """Whether the voices are enabled and there is a key (and a region, if it needs one) to use them with."""
        if not self._state().get("enabled") or keys.key(self.SERVICE) is None:
            return False
        return bool(keys.extra(self.SERVICE)) if self.NEEDS_REGION else True

    def enable(self) -> None:
        state = self._state()
        state["enabled"] = True
        self._write_state(state)

    def disable(self) -> None:
        """Disabled. The voices added stay listed, for when it's enabled again."""
        state = self._state()
        state["enabled"] = False
        self._write_state(state)

    def added_keys(self) -> list[str]:
        return [str(key) for key in self._state().get("added", [])]

    def add_voice(self, key: str) -> None:
        state = self._state()
        added = [str(item) for item in state.get("added", [])]
        if key not in added:
            added.append(key)
        state["added"] = added
        self._write_state(state)

    def remove_voice(self, key: str, *_unused) -> None:
        state = self._state()
        state["added"] = [str(item) for item in state.get("added", []) if item != key]
        self._write_state(state)

    # -- the voices ---------------------------------------------------------------------------------

    def _fetch(self, key: str, extra: str) -> list[OnlineVoice]:
        """Asks the service for its voices. Raises OSError with a readable message."""
        raise NotImplementedError

    def catalog(self) -> list[OnlineVoice]:
        """Every voice there is. Slow the first time (and when the kept list is old), which asks the
        service. Raises OSError with a readable message when that isn't possible."""
        kept = self._kept_list()
        try:
            fresh = time.time() - os.path.getmtime(self._catalog_file) < _CATALOG_MAX_AGE_SECONDS
        except OSError:
            fresh = False
        if kept and fresh:
            return kept
        key = keys.key(self.SERVICE)
        if key is None:
            if kept:
                return kept
            raise OSError(f"{self.LABEL} voices have no key set up.")
        try:
            voices = self._fetch(key, keys.extra(self.SERVICE))
        except OSError:
            if kept:
                return kept  # Offline: the list from before will do.
            raise
        os.makedirs(os.path.dirname(self._catalog_file), exist_ok=True)
        with open(self._catalog_file, "w", encoding="utf-8") as handle:
            json.dump([asdict(voice) for voice in voices], handle)
        return voices

    def _kept_list(self) -> list[OnlineVoice]:
        try:
            with open(self._catalog_file, encoding="utf-8") as handle:
                return [OnlineVoice(**item) for item in json.load(handle)]
        except (OSError, ValueError, TypeError):
            logging.getLogger(__name__).debug("Ignored an error (online_voices.py line 168)", exc_info=True)
            return []

    def _kept(self) -> dict[str, OnlineVoice]:
        return {voice.key: voice for voice in self._kept_list()}

    def label_for_key(self, key: str) -> str:
        """The name a voice has in My Voices and the dropdowns: "[OpenAI] tts-1:alloy (Standard)"."""
        voice = self._kept().get(key)
        return f"{self.VOICE_PREFIX}{key} ({voice.quality})" if voice else f"{self.VOICE_PREFIX}{key}"

    def key_for_label(self, label: str) -> str | None:
        if not label.startswith(self.VOICE_PREFIX):
            return None
        return label.removeprefix(self.VOICE_PREFIX).partition(" (")[0] or None

    def columns_for_key(self, key: str) -> tuple[str, str, str]:
        """A voice's name, its language and its type, for the columns of a list."""
        voice = self._kept().get(key)
        if voice is None:
            return key, "", ""
        return voice.name, voice.language_name, f"Type: {voice.quality}"

    def voices_for_added(self) -> list[str]:
        return [self.label_for_key(key) for key in self.added_keys()]

    # -- speaking ------------------------------------------------------------------------------------

    def test_key(self, key: str, extra: str = "") -> str:
        """Slow. Asks the service something small with this key, to see that it works: a few words saying
        what it answered. Raises OSError with a readable message."""
        raise NotImplementedError

    def _speak(self, part: str, voice: OnlineVoice, key: str, extra: str, speed: int) -> tuple[np.ndarray, int] | None:
        """One part of the text spoken: 16-bit mono samples and their sample rate. Raises OSError."""
        raise NotImplementedError

    def synthesize(
        self, text: str, voice: str, speed: int, is_cancelled: Callable[[], bool] | None = None
    ) -> tuple[np.ndarray, int] | None:
        """The text spoken, as 16-bit mono samples and their sample rate. Slow, and over the internet.
        voice is a voice's key. Returns None if is_cancelled turned True first. Raises RuntimeError with
        a readable message when the service can't speak."""
        key = keys.key(self.SERVICE)
        if key is None:
            raise RuntimeError(f"{self.LABEL} voices have no key set up.")
        known = self._kept().get(voice) or OnlineVoice(voice, voice, "", "", "Standard")
        pieces: list[np.ndarray] = []
        sample_rate = 0
        for part in google_voices.split_for_service(text, _MAX_PART_CHARACTERS):
            if is_cancelled is not None and is_cancelled():
                return None
            try:
                spoken = self._speak(part, known, key, keys.extra(self.SERVICE), speed)
            except OSError as error:
                raise RuntimeError(str(error)) from error
            if spoken is not None:
                pieces.append(spoken[0])
                sample_rate = spoken[1]
        if not pieces:
            return None
        return (np.concatenate(pieces) if len(pieces) > 1 else pieces[0]), sample_rate


def _request(url: str, headers: dict, body: bytes | None = None, describe=None) -> bytes:
    """One request, and the answer's bytes. Raises OSError with a readable message."""
    request = urllib.request.Request(url, data=body, headers={"User-Agent": web.USER_AGENT, **headers})
    try:
        with web.urlopen(request, timeout=_TIMEOUT_SECONDS) as response:
            return response.read()
    except urllib.error.HTTPError as error:
        raise OSError(describe(error) if describe else f"Error {error.code}") from error
    except (urllib.error.URLError, TimeoutError) as error:
        raise OSError(f"Couldn't reach the service{web.explain(error)}. Check your internet connection.") from error


def _json(url: str, headers: dict, body: dict | None = None, describe=None):
    data = None if body is None else json.dumps(body).encode("utf-8")
    if data is not None:
        headers = {"Content-Type": "application/json", **headers}
    try:
        return json.loads(_request(url, headers, data, describe))
    except ValueError as error:
        raise OSError("The service's answer wasn't what was expected.") from error


# -- OpenAI -----------------------------------------------------------------------------------------


class OpenAIVoices(OnlineVoiceEngine):
    ID = "openai"
    LABEL = "OpenAI"
    VOICE_PREFIX = "[OpenAI] "
    SERVICE = keys.OPENAI
    # The voices every size has, and the sizes: the standard one starts sooner, the HD one sounds better.
    _NAMES = ("alloy", "ash", "coral", "echo", "fable", "nova", "onyx", "sage", "shimmer")
    _MODELS = (("tts-1", "Standard"), ("tts-1-hd", "HD"))

    def _describe(self, error: urllib.error.HTTPError) -> str:
        return ai_translators.describe_error(keys.OPENAI, error)

    def _fetch(self, key: str, extra: str) -> list[OnlineVoice]:
        # OpenAI has no list to ask for: these are its voices.
        return [
            OnlineVoice(f"{model}:{name}", name.capitalize(), "Any language", "", kind)
            for model, kind in self._MODELS
            for name in self._NAMES
        ]

    def test_key(self, key: str, extra: str = "") -> str:
        data = _json("https://api.openai.com/v1/models", {"Authorization": f"Bearer {key.strip()}"}, describe=self._describe)
        return f"OpenAI answered, and knows {len(data.get('data', []))} models."

    def _speak(self, part: str, voice: OnlineVoice, key: str, extra: str, speed: int):
        model, _, name = voice.key.partition(":")
        body = {"model": model, "voice": name, "input": part, "response_format": "wav", "speed": max(0.25, min(4.0, speed / 100))}
        wav = _request(
            "https://api.openai.com/v1/audio/speech",
            {"Authorization": f"Bearer {key}", "Content-Type": "application/json"},
            json.dumps(body).encode("utf-8"),
            self._describe,
        )
        return samples_from_wav(wav)


# -- Microsoft Azure Speech ----------------------------------------------------------------------------


class AzureVoices(OnlineVoiceEngine):
    ID = "azure"
    LABEL = "Azure"
    VOICE_PREFIX = "[Azure] "
    SERVICE = keys.AZURE_SPEECH
    NEEDS_REGION = True

    @staticmethod
    def _describe(error: urllib.error.HTTPError) -> str:
        if error.code == 401:
            return "Microsoft says the key isn't valid, or its region is wrong. Check both."
        if error.code == 403:
            return "Microsoft refused the key. The free amount for this month may be used up, or the key can't use Speech."
        if error.code == 429:
            return "Microsoft says there were too many requests. Try again in a moment."
        return f"Microsoft Speech: error {error.code}"

    def _base(self, region: str) -> str:
        return f"https://{region.strip().lower()}.tts.speech.microsoft.com/cognitiveservices/"

    def _fetch(self, key: str, extra: str) -> list[OnlineVoice]:
        data = _json(self._base(extra) + "voices/list", {"Ocp-Apim-Subscription-Key": key}, describe=self._describe)
        voices = []
        for item in data:
            try:
                short = str(item["ShortName"])
                kind = "HD" if "HD" in short else str(item.get("VoiceType", "Neural")).title()
                voices.append(
                    OnlineVoice(
                        short,
                        str(item.get("DisplayName") or item.get("LocalName") or short),
                        google_voices.language_name_of(str(item.get("Locale", ""))),
                        str(item.get("Gender", "")).title(),
                        kind,
                    )
                )
            except (KeyError, TypeError):
                logging.getLogger(__name__).debug("Ignored an error (online_voices.py line 338)", exc_info=True)
                continue
        return sorted(voices, key=lambda voice: (voice.language, voice.kind, voice.display))

    def test_key(self, key: str, extra: str = "") -> str:
        return f"Microsoft answered, and has {len(self._fetch(key.strip(), extra))} voices."

    def _speak(self, part: str, voice: OnlineVoice, key: str, extra: str, speed: int):
        locale = "-".join(voice.key.split("-")[:2])
        rate = max(0.5, min(2.0, speed / 100))
        ssml = (
            f"<speak version='1.0' xml:lang='{locale}'><voice name='{voice.key}'>"
            f"<prosody rate='{rate:.2f}'>{escape(part)}</prosody></voice></speak>"
        )
        wav = _request(
            self._base(extra) + "v1",
            {
                "Ocp-Apim-Subscription-Key": key,
                "Content-Type": "application/ssml+xml",
                "X-Microsoft-OutputFormat": "riff-24khz-16bit-mono-pcm",
            },
            ssml.encode("utf-8"),
            self._describe,
        )
        return samples_from_wav(wav)


# -- ElevenLabs --------------------------------------------------------------------------------------


class ElevenLabsVoices(OnlineVoiceEngine):
    ID = "elevenlabs"
    LABEL = "ElevenLabs"
    VOICE_PREFIX = "[ElevenLabs] "
    SERVICE = keys.ELEVENLABS
    _MODEL = "eleven_multilingual_v2"

    @staticmethod
    def _describe(error: urllib.error.HTTPError) -> str:
        if error.code in (401, 403):
            return "ElevenLabs says the key isn't valid. Check that all of it was copied."
        if error.code == 429 or error.code == 402:
            return "ElevenLabs says the free amount for this month is used up, or there were too many requests."
        try:
            detail = json.load(error).get("detail")
            message = detail.get("message") if isinstance(detail, dict) else detail
        except (ValueError, OSError, AttributeError):
            message = None
        return f"ElevenLabs: {message or f'error {error.code}'}"

    def _fetch(self, key: str, extra: str) -> list[OnlineVoice]:
        data = _json("https://api.elevenlabs.io/v1/voices", {"xi-api-key": key}, describe=self._describe)
        voices = []
        for item in data.get("voices", []):
            try:
                labels = item.get("labels") or {}
                voices.append(
                    OnlineVoice(
                        str(item["voice_id"]),
                        str(item["name"]),
                        str(labels.get("accent") or "Many languages").title(),
                        str(labels.get("gender") or "").title(),
                        str(item.get("category") or "Voice").title(),
                    )
                )
            except (KeyError, TypeError):
                logging.getLogger(__name__).debug("Ignored an error (online_voices.py line 404)", exc_info=True)
                continue
        return sorted(voices, key=lambda voice: (voice.kind, voice.display.lower()))

    def test_key(self, key: str, extra: str = "") -> str:
        data = _json("https://api.elevenlabs.io/v1/user/subscription", {"xi-api-key": key.strip()}, describe=self._describe)
        try:
            return f"ElevenLabs says {int(data['character_count']):,} of {int(data['character_limit']):,} characters are used this month."
        except (KeyError, TypeError, ValueError):
            return "ElevenLabs answered."

    def _speak(self, part: str, voice: OnlineVoice, key: str, extra: str, speed: int):
        body = {"text": part, "model_id": self._MODEL, "voice_settings": {"speed": max(0.7, min(1.2, speed / 100))}}
        raw = _request(
            f"https://api.elevenlabs.io/v1/text-to-speech/{voice.key}?output_format=pcm_24000",
            {"xi-api-key": key, "Content-Type": "application/json"},
            json.dumps(body).encode("utf-8"),
            self._describe,
        )
        if len(raw) < 2:
            return None
        return np.frombuffer(raw[: len(raw) // 2 * 2], dtype=np.int16).copy(), 24000


# Every online voice engine, Google's first. google_voices is a module with the same names.
ENGINES: dict[str, object] = {
    google_voices.ID: google_voices,
    "openai": OpenAIVoices(),
    "azure": AzureVoices(),
    "elevenlabs": ElevenLabsVoices(),
}


# How far a custom voice's pitch can go, in half steps (the same as for the other voices).
PITCH_LIMIT = 12.0


def synthesize(engine, text: str, voice, speed: int, is_cancelled: Callable[[], bool] | None = None):
    """The text spoken with an online engine, as 16-bit mono samples and their sample rate (see the
    engines' synthesize). voice is an online voice's key, or (key, pitch in half steps) for a custom
    voice. None for the engines' services can't change the pitch, so it is made by playing the sound
    faster or slower, which also changes how fast it speaks: the speed asked for is changed by the same
    amount the other way, so the length stays about the same."""
    key, pitch = voice if isinstance(voice, tuple) else (voice, 0.0)
    ratio = 2 ** (max(-PITCH_LIMIT, min(PITCH_LIMIT, pitch)) / 12)
    result = engine.synthesize(text, key, max(1, round(speed / ratio)), is_cancelled)
    if result is None or ratio == 1.0:
        return result
    samples, sample_rate = result
    if samples.size > 1:
        positions = np.arange(0, samples.size - 1, ratio)
        samples = np.interp(positions, np.arange(samples.size), samples).astype(np.int16)
    return samples, sample_rate


def engine_for_label(label: str):
    """The engine a voice (by its name) belongs to, or None when it isn't an online voice."""
    return next((engine for engine in ENGINES.values() if label.startswith(engine.VOICE_PREFIX)), None)


def all_added_labels() -> list[str]:
    """The voices added to My Voices from every online engine that is enabled."""
    return [label for engine in ENGINES.values() if engine.is_installed() for label in engine.voices_for_added()]

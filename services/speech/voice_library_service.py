"""Which voices the app offers: the list the user picked ("My Voices", what
shows up in every voice dropdown) and the custom voices they made. No
Qt/UI code here: callers read and change the lists, and this saves them for
the whole app (voices are tied to this PC, so they're not part of a layout).

Every voice is known by a name string: Windows voices by their own name,
Piper voices by services.speech.piper_service.label_for_key, custom voices by
CustomVoice.label. Layouts and the scan history keep just that string.

A custom voice is made from a Piper voice (all four settings apply), from a
Windows voice (only the pitch applies), from Kokoro (a blend of two voices, and
the pitch; or an imported voice mix, and the pitch) or from an online voice
(only the pitch applies).
"""
import logging
import json
import os
from dataclasses import dataclass

from constants import APP_DOCUMENTS_DIR
from services.speech import kokoro_service, online_voices, piper_service
from services.speech.piper_service import VOICE_PREFIX, VoiceSettings

VOICES_PATH = os.path.join(APP_DOCUMENTS_DIR, "voices.json")
_CUSTOM_SUFFIX = " (custom)"
PIPER, WINDOWS, KOKORO = "piper", "windows", "kokoro"
# Added before a custom Windows voice's name, like VOICE_PREFIX is for Piper ones.
WINDOWS_CUSTOM_PREFIX = "[Windows] "


@dataclass
class CustomVoice:
    name: str
    # Which kind of voice it's made from: PIPER, WINDOWS or KOKORO.
    engine: str = PIPER
    # The Piper or Kokoro voice's key (a downloaded one), or the Windows voice's own name.
    base: str = ""
    noise_scale: float = piper_service.DEFAULT_NOISE_SCALE
    noise_w: float = piper_service.DEFAULT_NOISE_W
    sentence_silence: float = piper_service.DEFAULT_SENTENCE_SILENCE
    pitch: float = 0.0
    # Made from Kokoro: a second voice blended in and how much of it (percent), or an
    # imported mix's file and the letter of the language it speaks (then base is empty).
    blend_with: str = ""
    blend: float = 0.0
    mix_file: str = ""
    language: str = ""
    # Made from a multi-speaker Piper voice: which speaker (0 is the first).
    speaker: int = 0

    @property
    def label(self) -> str:
        prefix = {PIPER: VOICE_PREFIX, KOKORO: kokoro_service.VOICE_PREFIX}.get(self.engine, WINDOWS_CUSTOM_PREFIX)
        online = online_voices.ENGINES.get(self.engine)
        if online is not None:
            # Not the online engine's own prefix, which would make it look like one of its voices.
            prefix = f"[{online.LABEL} custom] "
        return f"{prefix}{self.name}{_CUSTOM_SUFFIX}"

    def kokoro_mix(self) -> kokoro_service.VoiceMix:
        """How to speak it, for a custom voice made from Kokoro."""
        return kokoro_service.VoiceMix(self.base, self.blend_with, self.blend, self.mix_file, self.language, self.pitch)

    def settings(self) -> VoiceSettings:
        """How to speak it, for a custom voice made from a Piper voice."""
        return VoiceSettings(self.base, self.noise_scale, self.noise_w, self.sentence_silence, self.pitch, self.speaker)

    def to_dict(self) -> dict:
        return {
            "name": self.name,
            "engine": self.engine,
            "base": self.base,
            "noise_scale": self.noise_scale,
            "noise_w": self.noise_w,
            "sentence_silence": self.sentence_silence,
            "pitch": self.pitch,
            "blend_with": self.blend_with,
            "blend": self.blend,
            "mix_file": self.mix_file,
            "language": self.language,
            "speaker": self.speaker,
        }

    @classmethod
    def from_dict(cls, data: dict) -> "CustomVoice":
        return cls(
            name=str(data["name"]),
            engine=str(data.get("engine", PIPER)),
            # Voices saved before there were Windows ones call it base_key.
            base=str(data["base"] if "base" in data else data["base_key"]),
            noise_scale=float(data.get("noise_scale", piper_service.DEFAULT_NOISE_SCALE)),
            noise_w=float(data.get("noise_w", piper_service.DEFAULT_NOISE_W)),
            sentence_silence=float(data.get("sentence_silence", piper_service.DEFAULT_SENTENCE_SILENCE)),
            pitch=float(data.get("pitch", 0.0)),
            blend_with=str(data.get("blend_with", "")),
            blend=float(data.get("blend", 0.0)),
            mix_file=str(data.get("mix_file", "")),
            language=str(data.get("language", "")),
            speaker=int(data.get("speaker", 0)),
        )


class VoiceLibrary:
    def __init__(self, path: str = VOICES_PATH) -> None:
        self._path = path
        # None until the user first changes the list: then every Windows voice shows.
        self.my_voices: list[str] | None = None
        self.custom_voices: list[CustomVoice] = []
        # Names the user gave voices (voice -> name), shown instead of the voice's own name.
        self.given_names: dict[str, str] = {}
        self.load()

    def load(self) -> None:
        try:
            with open(self._path, encoding="utf-8") as handle:
                data = json.load(handle)
        except (OSError, ValueError):
            logging.getLogger(__name__).debug("Ignored an error (voice_library_service.py line 110)", exc_info=True)
            return
        saved = data.get("my_voices")
        self.my_voices = [piper_service.upgrade_label(str(name)) for name in saved] if isinstance(saved, list) else None
        names = data.get("given_names")
        self.given_names = {str(voice): str(name) for voice, name in names.items()} if isinstance(names, dict) else {}
        self.custom_voices = []
        for entry in data.get("custom_voices", []):
            try:
                self.custom_voices.append(CustomVoice.from_dict(entry))
            except (KeyError, TypeError, ValueError):
                logging.getLogger(__name__).debug("Ignored an error (voice_library_service.py line 118)", exc_info=True)
                continue

    def save(self) -> None:
        os.makedirs(os.path.dirname(self._path), exist_ok=True)
        with open(self._path, "w", encoding="utf-8") as handle:
            json.dump(
                {
                    "my_voices": self.my_voices,
                    "custom_voices": [voice.to_dict() for voice in self.custom_voices],
                    "given_names": self.given_names,
                },
                handle,
                indent=2,
            )

    # -- what's offered -------------------------------------------------------------------

    def available(self, system_voices: list[str]) -> list[str]:
        """Every voice that could be in My Voices: the system's, the downloaded Piper
        voices and the custom ones. Piper ones only while Piper is installed."""
        voices = list(system_voices)
        if piper_service.is_installed():
            voices += [piper_service.label_for_key(key) for key in piper_service.installed_keys()]
        voices += [kokoro_service.label_for_key(key) for key in kokoro_service.voice_keys()]
        voices += online_voices.all_added_labels()
        voices += [voice.label for voice in self.custom_voices if self._usable(voice, system_voices)]
        return voices

    def shown(self, system_voices: list[str]) -> list[str]:
        """My Voices, in order: what goes in the voice dropdowns. A voice that's
        gone (uninstalled, deleted) is left out."""
        available = set(self.available(system_voices))
        if self.my_voices is None:
            return list(system_voices)
        shown = [name for name in self.my_voices if name in available]
        return shown or list(system_voices)

    def listing(self, system_voices: list[str]) -> list[tuple[str, bool]]:
        """My Voices as the Voice Manager lists them: every voice in the list, and whether it can be used now. A
        voice whose add-on is gone stays in the list (greyed out there, and not in the dropdowns), so a layout or a
        shared loadout that uses it keeps it, and it works again when the add-on is back."""
        if self.my_voices is None:
            return [(voice, True) for voice in system_voices]
        available = set(self.available(system_voices))
        entries = [(voice, voice in available) for voice in self.my_voices]
        if any(ok for _, ok in entries):
            return entries
        # Nothing in the list can be used: the dropdowns fall back to the system's voices (see shown()).
        return [(voice, True) for voice in system_voices] + entries

    def set_my_voices(self, voices: list[str]) -> None:
        self.my_voices = list(voices)
        self.save()

    def given_name(self, voice: str) -> str:
        """The name the user gave the voice, or "" when it has its own."""
        return self.given_names.get(voice, "")

    def set_given_name(self, voice: str, name: str) -> None:
        """Gives the voice a name to show instead of its own; an empty name goes back to the voice's own."""
        if name:
            self.given_names[voice] = name
        else:
            self.given_names.pop(voice, None)
        self.save()

    # -- custom voices ----------------------------------------------------------------------

    def custom(self, name: str) -> CustomVoice | None:
        return next((voice for voice in self.custom_voices if voice.name.lower() == name.lower()), None)

    def custom_by_label(self, label: str) -> CustomVoice | None:
        return next((voice for voice in self.custom_voices if voice.label == label), None)

    def save_custom(self, voice: CustomVoice, replacing: str | None = None) -> None:
        """Add a custom voice, or replace the one named `replacing` (a rename keeps
        its place in My Voices if it was in it). A new voice isn't in My Voices until
        the user puts it there."""
        old = self.custom(replacing) if replacing else None
        if old is not None:
            self.custom_voices[self.custom_voices.index(old)] = voice
            if self.my_voices is not None:
                self.my_voices = [voice.label if name == old.label else name for name in self.my_voices]
        else:
            self.custom_voices.append(voice)
        self.save()

    def delete_custom(self, name: str) -> None:
        voice = self.custom(name)
        if voice is None:
            return
        kokoro_service.delete_mix_file(voice.mix_file)
        self.custom_voices.remove(voice)
        if self.my_voices is not None:
            self.my_voices = [entry for entry in self.my_voices if entry != voice.label]
        self.save()

    # -- speaking ---------------------------------------------------------------------------

    def piper_settings(self, label: str) -> VoiceSettings | None:
        """How to speak a Piper voice by its name, or None if it isn't one that exists."""
        if not label.startswith(VOICE_PREFIX) or not piper_service.is_installed():
            return None
        for voice in self.custom_voices:
            if voice.label == label and voice.engine == PIPER and voice.base in piper_service.installed_keys():
                return voice.settings()
        for key in piper_service.installed_keys():
            if piper_service.label_for_key(key) == label:
                return VoiceSettings(key)
        return None

    def _usable(self, voice: CustomVoice, system_voices: list[str]) -> bool:
        """Whether the voice a custom voice is made from is still there."""
        if voice.engine == WINDOWS:
            return voice.base in system_voices
        online = online_voices.ENGINES.get(voice.engine)
        if online is not None:
            return online.is_installed() and voice.base in online.added_keys()
        if voice.engine == KOKORO:
            if not kokoro_service.is_installed():
                return False
            if voice.mix_file:
                return os.path.exists(voice.mix_file)
            keys = kokoro_service.voice_keys()
            return voice.base in keys and (not voice.blend_with or voice.blend_with in keys)
        return piper_service.is_installed() and voice.base in piper_service.installed_keys()


voice_library = VoiceLibrary()

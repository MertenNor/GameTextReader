"""Text-to-speech playback. No Qt/UI code here: callers (a button, a hotkey,
an automation) hand this service text (and, optionally, rate/volume/voice)
and it speaks it aloud - they never call SAPI directly, so there's exactly
one place that logic lives no matter how a read gets triggered.

Four engines: Windows SAPI (via pywin32's COM binding, the same mechanism the
previous version used), Windows' newer voices (see services/speech/windows_voices.py), Piper
(see services/speech/piper_service.py) and Kokoro (see services/speech/kokoro_service.py), the last
two speaking only while their add-ons are installed. Which one speaks is set by the voice
chosen with set_voice(): Piper voices are named "[Piper] ..." and Kokoro voices
"[Kokoro] ...", and Windows' newer voices are told from the older ones by their names.
"""
import logging
import sys
import threading
from collections.abc import Callable
from xml.sax.saxutils import escape

from services.speech import kokoro_service, online_voices, piper_service, windows_voices
from services.speech.audio_player import AudioPlayer
from services.speech.chunk_speaker import START_IMMEDIATELY, START_WAIT, ChunkSpeaker
from services.speech.piper_service import VOICE_PREFIX
from services.speech.voice_library_service import KOKORO, PIPER, CustomVoice, voice_library

WINDOWS_SAPI = "windows_sapi"

AVAILABLE_ENGINES: list[str] = [WINDOWS_SAPI] if sys.platform == "win32" else []

ENGINE_LABELS: dict[str, str] = {
    WINDOWS_SAPI: "Windows SAPI",
}

_SVSF_ASYNC = 1
_SVSF_PURGE_BEFORE_SPEAK = 2
_SVSF_IS_XML = 8
# SpVoice.Status.RunningState while it's still reading (paused included).
_SRSE_IS_SPEAKING = 2

DEFAULT_VOLUME = 100

# Read speed as a percentage of the voice's normal speed (100 = normal).
# Each engine maps this onto its own native scale inside this service.
SPEED_DEFAULT = 100
SPEED_MIN = 10
SPEED_MAX = 500


class TtsService:
    """Owns the one live SAPI voice object, so rate/volume/voice selection
    persists across calls instead of resetting on every speak()."""

    def __init__(self) -> None:
        self._voice = None
        self.is_paused = False
        self._player = AudioPlayer()
        self._piper = ChunkSpeaker(
            self._player, piper_service.synthesize, lambda voice: voice.sentence_silence, start=START_WAIT, name="Piper"
        )
        self._kokoro = ChunkSpeaker(
            self._player,
            kokoro_service.synthesize,
            lambda _voice: kokoro_service.SENTENCE_PAUSE,
            start=START_IMMEDIATELY,
            name="Kokoro",
        )
        # Windows' newer voices make a piece of speech at a time like the other two. Windows
        # puts its own pause after a sentence, so only a short one is added between pieces.
        self._modern = ChunkSpeaker(
            self._player, windows_voices.synthesize, lambda _voice: 0.1, start=START_IMMEDIATELY, name="Windows"
        )
        # The online voices (Google's and the others) are spoken over the internet, a piece at a time.
        self._online = {
            engine.ID: ChunkSpeaker(
                self._player,
                lambda text, voice, speed, is_cancelled=None, engine=engine: online_voices.synthesize(
                    engine, text, voice, speed, is_cancelled
                ),
                lambda _voice, engine=engine: engine.SENTENCE_PAUSE,
                start=START_IMMEDIATELY,
                name=engine.LABEL,
            )
            for engine in online_voices.ENGINES.values()
        }
        self._chunk_speakers = (self._piper, self._kokoro, self._modern, *self._online.values())
        # The names of Windows' newer voices, among the system voices.
        self._modern_voices: set[str] = set()
        # For a Piper or Kokoro voice: who speaks it, and the voice as that speaker takes
        # it (Piper's settings, or Kokoro's key). None for both when a Windows voice is chosen.
        self._speaker: ChunkSpeaker | None = None
        self._chunk_voice: object | None = None
        self._system_voices: list[str] | None = None
        # A custom Windows voice's pitch on SAPI's own scale, 0 for none.
        self._sapi_pitch = 0
        self._volume = DEFAULT_VOLUME
        # What's been got ready in the background already (see prepare_voice).
        self._prepared: set[tuple] = set()
        self._prepare_lock = threading.Lock()

    def system_voices(self) -> list[str]:
        """Every Windows voice there is. Windows is asked once and the answer kept, since
        asking takes a few milliseconds and the lists ask often; refresh_system_voices()
        asks again."""
        if self._system_voices is None:
            self.refresh_system_voices()
        return list(self._system_voices)

    def refresh_system_voices(self) -> None:
        older = [voice.GetDescription() for voice in self._sapi_voice().GetVoices()]
        newer = [name for name in windows_voices.voice_names() if name not in older]
        self._modern_voices = set(newer)
        self._system_voices = older + newer

    def list_numbered_voices(self) -> list[tuple[int, str]]:
        """My Voices, each with its number: the voice's place among all the installed
        voices, so it's the same wherever voices are listed."""
        system = self.system_voices()
        numbers = {voice: number for number, voice in enumerate(voice_library.available(system), start=1)}
        return [(numbers.get(voice, 0), voice) for voice in voice_library.shown(system)]

    def prepare_voice(self, voice_name: str | None) -> None:
        """Gets a Piper or Kokoro voice ready in the background (loaded, and warmed up), so
        the first read with it isn't slow. A Windows voice needs nothing. Safe to call as
        often as you like: each voice is only got ready once."""
        if not voice_name:
            return
        job: tuple[tuple, Callable[[], None]] | None = None
        custom = voice_library.custom_by_label(voice_name)
        if custom is not None:
            if custom.engine == PIPER:
                job = (("piper", custom.base), lambda: piper_service.prepare(custom.base))
            elif custom.engine == KOKORO:
                job = (("kokoro", tuple(kokoro_service.voice_keys())), lambda: kokoro_service.prepare(custom.kokoro_mix()))
        elif voice_name.startswith(VOICE_PREFIX):
            settings = voice_library.piper_settings(voice_name)
            if settings is not None:
                job = (("piper", settings.key), lambda: piper_service.prepare(settings.key))
        elif voice_name.startswith(kokoro_service.VOICE_PREFIX):
            key = kokoro_service.key_for_label(voice_name)
            if key is not None:
                job = (("kokoro", tuple(kokoro_service.voice_keys())), lambda: kokoro_service.prepare(key))
        if job is None:
            return
        marker, work = job
        with self._prepare_lock:
            if marker in self._prepared:
                return
            self._prepared.add(marker)

        def run() -> None:
            try:
                work()
            except Exception:  # noqa: BLE001 - a background head start must never bother anyone
                logging.getLogger(__name__).debug("Couldn't get %s ready", voice_name, exc_info=True)

        threading.Thread(target=run, name="voice-prepare", daemon=True).start()

    def configure_speaking(self, engine: str, start: str, split: str) -> None:
        """How Piper ("piper") or Kokoro ("kokoro") turn text into speech: when to start
        speaking and how to cut the text (see chunk_speaker). Applies to what's read next."""
        speaker = {"piper": self._piper, "kokoro": self._kokoro}.get(engine)
        if speaker is not None:
            speaker.configure(start, split)

    def set_voice(self, voice_name: str) -> None:
        custom = voice_library.custom_by_label(voice_name)
        if custom is not None:
            if custom.engine == PIPER and voice_library.piper_settings(voice_name) is None:
                raise ValueError(f"Voice not found: {voice_name}")
            if custom.engine == KOKORO and not kokoro_service.is_installed():
                raise ValueError(f"Voice not found: {voice_name}")
            online_engine = online_voices.ENGINES.get(custom.engine)
            if online_engine is not None and not online_engine.is_installed():
                raise ValueError(f"Voice not found: {voice_name}")
            self.set_custom_voice(custom)
            return
        if voice_name.startswith(VOICE_PREFIX):
            settings = voice_library.piper_settings(voice_name)
            if settings is None:
                raise ValueError(f"Voice not found: {voice_name}")
            self._speaker, self._chunk_voice = self._piper, settings
            self._sapi_pitch = 0
            return
        if voice_name.startswith(kokoro_service.VOICE_PREFIX):
            key = kokoro_service.key_for_label(voice_name)
            if key is None:
                raise ValueError(f"Voice not found: {voice_name}")
            self._speaker, self._chunk_voice = self._kokoro, key
            self._sapi_pitch = 0
            return
        online = online_voices.engine_for_label(voice_name)
        if online is not None:
            key = online.key_for_label(voice_name)
            if key is None or not online.is_installed():
                raise ValueError(f"Voice not found: {voice_name}")
            self._speaker, self._chunk_voice = self._online[online.ID], key
            self._sapi_pitch = 0
            return
        if voice_name in self._modern_voice_names():
            self._speaker, self._chunk_voice = self._modern, voice_name
            self._sapi_pitch = 0
            return
        self._speaker, self._chunk_voice = None, None
        self._sapi_pitch = 0
        self._select_sapi_voice(voice_name)

    def _modern_voice_names(self) -> set[str]:
        self.system_voices()  # Asks Windows once, which fills this in.
        return self._modern_voices

    def set_custom_voice(self, custom: CustomVoice) -> None:
        """Speak with this custom voice's settings, e.g. to try one before saving it."""
        if custom.engine == PIPER:
            self._speaker, self._chunk_voice = self._piper, custom.settings()
            self._sapi_pitch = 0
        elif custom.engine == KOKORO:
            self._speaker, self._chunk_voice = self._kokoro, custom.kokoro_mix()
            self._sapi_pitch = 0
        elif custom.engine in self._online:
            # Made from an online voice: its key and the pitch.
            self._speaker, self._chunk_voice = self._online[custom.engine], (custom.base, custom.pitch)
            self._sapi_pitch = 0
        elif custom.base in self._modern_voice_names():
            self._speaker, self._chunk_voice = self._modern, (custom.base, custom.pitch)
            self._sapi_pitch = 0
        else:
            self._speaker, self._chunk_voice = None, None
            self._select_sapi_voice(custom.base)
            self._sapi_pitch = _pitch_to_sapi(custom.pitch)

    def _select_sapi_voice(self, voice_name: str) -> None:
        for voice in self._sapi_voice().GetVoices():
            if voice.GetDescription() == voice_name:
                self._sapi_voice().Voice = voice
                return
        raise ValueError(f"Voice not found: {voice_name}")

    def is_generating(self) -> bool:
        """Making speech with nothing to hear yet (Piper and Kokoro take a moment to start)."""
        return any(speaker.is_generating() for speaker in self._chunk_speakers)

    def set_volume(self, volume: int) -> None:
        """0 to 100 - SAPI's own hard range, rejects anything outside it."""
        self._volume = volume
        self._sapi_voice().Volume = volume

    def speak(self, text: str, interrupt: bool = True, speed: int = SPEED_DEFAULT) -> None:
        # Purge-before-speak: by default a new read interrupts whatever's
        # currently playing rather than queueing behind it ("interrupt on new
        # scan"; it isn't SAPI's default, which would otherwise
        # queue). interrupt=False skips the purge flag, so SAPI queues the
        # new text behind whatever's still speaking instead - the per-area
        # "Read After Current Speech Finishes" setting.
        flags = _SVSF_ASYNC | _SVSF_PURGE_BEFORE_SPEAK if interrupt else _SVSF_ASYNC
        # A paused voice stays silent until resumed, new text included.
        self._resume_if_paused()
        if self._speaker is not None:
            if interrupt:
                self._sapi_voice().Speak("", _SVSF_PURGE_BEFORE_SPEAK)
                for other in self._chunk_speakers:
                    if other is not self._speaker:
                        other.stop()
            self._speaker.speak(text, self._chunk_voice, speed, self._volume, interrupt)
            return
        if interrupt:
            for speaker in self._chunk_speakers:
                speaker.stop()
        self._sapi_voice().Rate = _speed_to_sapi_rate(speed)
        if self._sapi_pitch:
            # SAPI changes the pitch through markup in the text, so the text itself is
            # escaped to be read as text.
            text = f'<pitch middle="{self._sapi_pitch:+d}"/>{escape(text)}'
            flags |= _SVSF_IS_XML
        self._sapi_voice().Speak(text, flags)

    def stop(self) -> None:
        self._resume_if_paused()
        for speaker in self._chunk_speakers:
            speaker.stop()
        self._sapi_voice().Speak("", _SVSF_PURGE_BEFORE_SPEAK)

    def pause(self) -> None:
        if not self.is_paused:
            self._sapi_voice().Pause()
            self._player.pause()
            self.is_paused = True

    def resume(self) -> None:
        self._resume_if_paused()

    def is_speaking(self) -> bool:
        """Still reading something, or paused partway through it."""
        return any(speaker.is_busy() for speaker in self._chunk_speakers) or self._sapi_voice().Status.RunningState == _SRSE_IS_SPEAKING

    def _resume_if_paused(self) -> None:
        # SAPI counts pauses, so each Pause() needs exactly one Resume().
        if self.is_paused:
            self._sapi_voice().Resume()
            self._player.resume()
            self.is_paused = False

    def _sapi_voice(self):
        if sys.platform != "win32":
            raise RuntimeError("Windows SAPI is only available on Windows")
        if self._voice is None:
            import win32com.client

            self._voice = win32com.client.Dispatch("SAPI.SpVoice")
            # SAPI's own default isn't documented/guaranteed, so set it
            # explicitly rather than trusting whatever a fresh SpVoice
            # object happens to start at.
            self._voice.Volume = DEFAULT_VOLUME
        return self._voice


def _pitch_to_sapi(semitones: float) -> int:
    """A pitch in half steps on SAPI's scale, -10 (lowest) to 10 (highest)."""
    return max(-10, min(10, round(semitones * 10 / 12)))


def _speed_to_sapi_rate(speed: int) -> int:
    """SAPI's Rate runs -10 (slowest) to 10 (fastest), with 0 as normal.
    Each 10% away from 100% is one Rate step, so anything at or above 200%
    is SAPI's fastest - the same mapping the previous version used."""
    return max(-10, min(10, (speed - 100) // 10))

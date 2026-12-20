"""Windows' newer voices: the ones in Windows Settings under Time & Language, Speech (Hazel,
George and Susan for British English, Mark, Jon for Norwegian and so on). They sound better than
the older "Desktop" voices SAPI lists, and browsers use them. SAPI doesn't offer them, so they are
asked for here, through the Windows speech API that Windows OCR also uses. No Qt/UI code here:
callers list the voice names, and get a text back as samples to play.
"""
import asyncio
import io
import sys
import threading
import wave
from collections.abc import Callable

import numpy as np

# How long to wait for Windows before giving up.
_TIMEOUT_SECONDS = 30
# Windows' own limits for how fast the voice speaks and how high it is.
_RATE_RANGE = (0.5, 6.0)
_PITCH_RANGE = (0.0, 2.0)


def is_available() -> bool:
    return sys.platform == "win32"


def voice_names() -> list[str]:
    """The names of the voices installed, like "Microsoft Hazel - English (United Kingdom)"."""
    if not is_available():
        return []
    try:
        return _run(_list_voices())
    except Exception:  # noqa: BLE001 - a computer without them just has none to offer
        return []


def synthesize(
    text: str,
    voice: "str | tuple[str, float]",
    speed: int,
    is_cancelled: Callable[[], bool] | None = None,
) -> tuple[np.ndarray, int] | None:
    """The text spoken, as 16-bit mono samples and their sample rate. Slow. voice is a voice's
    name, or (name, pitch in half steps). Returns None if is_cancelled turned True first, or
    nothing came out. Raises RuntimeError with a readable message when Windows can't speak."""
    name, pitch = voice if isinstance(voice, tuple) else (voice, 0.0)
    if is_cancelled is not None and is_cancelled():
        return None
    rate = max(_RATE_RANGE[0], min(_RATE_RANGE[1], speed / 100))
    pitch_ratio = max(_PITCH_RANGE[0], min(_PITCH_RANGE[1], 2 ** (pitch / 12)))
    try:
        wav = _run(_speak(text, name, rate, pitch_ratio))
    except RuntimeError:
        raise
    except Exception as error:  # noqa: BLE001 - Windows raises many kinds
        raise RuntimeError(f"Windows couldn't speak with {name}: {error}") from error
    if is_cancelled is not None and is_cancelled():
        return None
    return samples_from_wav(wav)


def _run(coroutine):
    """Runs a call to Windows on a thread of its own. If this thread has already set up COM
    in its own way (SAPI does), Windows' async calls wait forever for a message that never
    comes, so the call gets a fresh thread (as Windows OCR does)."""
    result: dict[str, object] = {}

    def work() -> None:
        try:
            result["value"] = asyncio.run(coroutine)
        except Exception as error:  # noqa: BLE001 - raised again on the caller's thread
            result["error"] = error

    thread = threading.Thread(target=work, daemon=True)
    thread.start()
    thread.join(_TIMEOUT_SECONDS)
    if thread.is_alive():
        raise RuntimeError("Windows did not answer in time")
    if "error" in result:
        raise result["error"]
    return result["value"]


def _full_name(voice) -> str:
    """The name Windows shows for a voice in its settings: "Microsoft Hazel - English (United Kingdom)"."""
    from winsdk.windows.globalization import Language

    return f"{voice.display_name} - {Language(voice.language).display_name}"


async def _list_voices() -> list[str]:
    from winsdk.windows.media.speechsynthesis import SpeechSynthesizer

    return [_full_name(voice) for voice in SpeechSynthesizer.all_voices]


async def _speak(text: str, name: str, rate: float, pitch: float) -> bytes:
    from winsdk.windows.media.speechsynthesis import SpeechSynthesizer
    from winsdk.windows.storage.streams import DataReader

    voice = next((item for item in SpeechSynthesizer.all_voices if _full_name(item) == name), None)
    if voice is None:
        raise RuntimeError(f"The Windows voice {name} isn't installed.")
    synthesizer = SpeechSynthesizer()
    synthesizer.voice = voice
    synthesizer.options.speaking_rate = rate
    synthesizer.options.audio_pitch = pitch
    stream = await synthesizer.synthesize_text_to_stream_async(text)
    reader = DataReader(stream.get_input_stream_at(0))
    await reader.load_async(stream.size)
    data = bytearray(stream.size)
    reader.read_bytes(data)
    return bytes(data)


def samples_from_wav(wav_bytes: bytes) -> tuple[np.ndarray, int] | None:
    """The 16-bit mono samples in a WAV file, and their sample rate."""
    with wave.open(io.BytesIO(wav_bytes)) as wav:
        rate, channels, width = wav.getframerate(), wav.getnchannels(), wav.getsampwidth()
        frames = wav.readframes(wav.getnframes())
    if width != 2 or not frames:
        return None
    samples = np.frombuffer(frames, dtype=np.int16)
    if channels > 1:
        samples = samples.reshape(-1, channels).mean(axis=1).astype(np.int16)
    return samples, rate

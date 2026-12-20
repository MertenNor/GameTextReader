"""Short sounds from a file, played at once without waiting (the hotkeys on and off sounds). No Qt/UI code here.
Windows only, through the system's own sound player; elsewhere nothing happens."""
import io
import logging
import sys
import threading
import wave

import numpy as np


def _quieter(path: str, volume: int) -> bytes | None:
    """The sound file with its samples turned down to volume percent, as a WAV file in memory (16 and 32-bit
    sounds only)."""
    with wave.open(path, "rb") as source:
        kinds = {2: np.int16, 4: np.int32}
        kind = kinds.get(source.getsampwidth())
        if kind is None:
            return None
        parameters = source.getparams()
        samples = np.frombuffer(source.readframes(source.getnframes()), dtype=kind)
    quieter = (samples.astype(np.float64) * (volume / 100)).astype(kind)
    out = io.BytesIO()
    with wave.open(out, "wb") as target:
        target.setparams(parameters)
        target.writeframes(quieter.tobytes())
    return out.getvalue()


def play_file(path: str, volume: int = 100) -> None:
    """volume: percent of the sound's own loudness."""
    if sys.platform != "win32":
        return
    try:
        import winsound

        if volume < 100:
            data = _quieter(path, max(volume, 0))
            if data is not None:
                # A sound from memory can't be played "asynchronously" (that is an error), so it plays on a thread.
                threading.Thread(target=lambda: winsound.PlaySound(data, winsound.SND_MEMORY), daemon=True).start()
                return
        winsound.PlaySound(path, winsound.SND_FILENAME | winsound.SND_ASYNC)
    except (ImportError, RuntimeError, OSError, wave.Error, EOFError):
        logging.getLogger(__name__).debug("Couldn't play %s", path, exc_info=True)

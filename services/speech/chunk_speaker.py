"""Speaking long text with an engine that makes audio a piece at a time (Piper,
Kokoro). No Qt/UI code here: callers hand speak() text and a voice. The text is
cut into pieces, each piece is made by the engine, and the audio is played either
as each piece is ready or all at once at the end (see the two choices below).
"""
import logging
import queue
import re
import threading
import time
from collections.abc import Callable

import numpy as np

from services.speech.audio_player import AudioPlayer

# When to start speaking.
START_IMMEDIATELY = "immediately"  # Each piece is spoken as soon as it's ready.
START_WAIT = "wait"  # All the text is made first, then spoken in one go: no small pauses.
# How to cut the text.
SPLIT_SENTENCES = "sentences"  # At . ! ? only.
SPLIT_SMART = "smart"  # Also long sentences, at their commas.

START_MODES = (START_IMMEDIATELY, START_WAIT)
SPLIT_MODES = (SPLIT_SENTENCES, SPLIT_SMART)

# A sentence shorter than this (in characters) is never cut at its commas, and the
# parts it's cut into are joined until each is at least as long as the second one.
_SMART_LONG_SENTENCE = 100
_SMART_MIN_PART = 40
# The pause between two parts of one sentence, in seconds.
_CLAUSE_PAUSE = 0.12

# Makes one piece of speech: (text, voice, read speed, is_cancelled) gives 16-bit
# mono samples and their sample rate, or None if it was cancelled or came out empty.
Synthesize = Callable[[str, object, int, Callable[[], bool]], "tuple[np.ndarray, int] | None"]


def split_text(text: str, split: str = SPLIT_SMART) -> list[tuple[str, bool]]:
    """The text cut into pieces, each with whether it ends a sentence (the pause
    after it is longer than after the part of a sentence)."""
    sentences = [part.strip() for part in re.split(r"(?<=[.!?])\s+|\n+", text.strip()) if part.strip()]
    pieces: list[tuple[str, bool]] = []
    for sentence in sentences:
        parts = _smart_parts(sentence) if split == SPLIT_SMART else [sentence]
        pieces += [(part, number == len(parts) - 1) for number, part in enumerate(parts)]
    return pieces


def _smart_parts(sentence: str) -> list[str]:
    """A long sentence cut after its commas (and ; and :), never into tiny parts."""
    if len(sentence) < _SMART_LONG_SENTENCE:
        return [sentence]
    parts: list[str] = []
    current = ""
    for part in re.split(r"(?<=[,;:])\s+", sentence):
        current = f"{current} {part}".strip()
        if len(current) >= _SMART_MIN_PART:
            parts.append(current)
            current = ""
    if current:
        if parts:
            parts[-1] = f"{parts[-1]} {current}"
        else:
            parts.append(current)
    return parts


class ChunkSpeaker:
    """Speaks text in a voice on its own thread."""

    def __init__(
        self,
        player: AudioPlayer,
        synthesize: Synthesize,
        sentence_pause: Callable[[object], float],
        start: str = START_IMMEDIATELY,
        split: str = SPLIT_SMART,
        name: str = "Speech",
    ) -> None:
        """sentence_pause(voice) is how long a pause the voice wants after a sentence. name
        is what the engine is called in the log."""
        self._name = name
        self._player = player
        self._synthesize = synthesize
        self._sentence_pause = sentence_pause
        self.start = start
        self.split = split
        self._jobs: queue.Queue = queue.Queue()
        self._lock = threading.Lock()
        # Raised by stop(): work queued or running before it is dropped.
        self._generation = 0
        self._pending = 0
        self._thread: threading.Thread | None = None

    def configure(self, start: str, split: str) -> None:
        """Takes effect with the next text spoken."""
        if start in START_MODES:
            self.start = start
        if split in SPLIT_MODES:
            self.split = split

    def speak(self, text: str, voice: object, speed: int, volume: int, interrupt: bool) -> None:
        if interrupt:
            self.stop()
        with self._lock:
            self._pending += 1
            generation = self._generation
            if self._thread is None:
                self._thread = threading.Thread(target=self._run, name="chunk-speaker", daemon=True)
                self._thread.start()
        self._jobs.put((generation, text, voice, speed, volume, self.start, self.split, time.perf_counter()))

    def stop(self) -> None:
        with self._lock:
            self._generation += 1
        self._player.stop()

    def is_busy(self) -> bool:
        with self._lock:
            return self._pending > 0 or self._player.is_playing()

    def is_generating(self) -> bool:
        """Making speech and nothing to hear yet: the wait before the first words (or
        before the next piece of a long text)."""
        with self._lock:
            return self._pending > 0 and not self._player.is_playing()

    def _run(self) -> None:
        while True:
            job = self._jobs.get()
            try:
                self._speak(*job)
            except Exception:  # noqa: BLE001 - one failed read must not end the thread
                logging.exception("Couldn't speak")
            finally:
                with self._lock:
                    self._pending -= 1

    def _speak(
        self, generation: int, text: str, voice: object, speed: int, volume: int, start: str, split: str, asked: float
    ) -> None:
        collected: list[np.ndarray] = []
        sample_rate = 0
        pause_before = 0.0
        pieces = split_text(text, split)
        logging.info(f"{self._name}: {len(text)} characters in {len(pieces)} piece(s), start {start}, split {split}")
        first_sound = True
        for piece, ends_sentence in pieces:
            if generation != self._generation:
                return
            result = self._synthesize(piece, voice, speed, lambda: generation != self._generation)
            if result is None:
                return
            samples, sample_rate = result
            if pause_before > 0:
                samples = np.concatenate([np.zeros(int(sample_rate * pause_before), dtype=np.int16), samples])
            pause_before = self._sentence_pause(voice) if ends_sentence else _CLAUSE_PAUSE
            if start == START_WAIT:
                collected.append(samples)
            elif not self._play(generation, samples, sample_rate, volume):
                return
            elif first_sound:
                first_sound = False
                logging.info(f"{self._name}: first sound {round((time.perf_counter() - asked) * 1000)} ms after it was asked for")
        if collected and not self._play(generation, np.concatenate(collected), sample_rate, volume):
            return
        if collected:
            logging.info(f"{self._name}: all of it made and playing {round((time.perf_counter() - asked) * 1000)} ms after it was asked for")

    def _play(self, generation: int, samples: np.ndarray, sample_rate: int, volume: int) -> bool:
        """Plays the samples, unless a Stop came first (False then)."""
        scaled = (samples.astype(np.float32) * (max(0, min(volume, 100)) / 100)).astype(np.int16)
        with self._lock:
            # Checked and queued together, so a Stop can't slip in between.
            if generation != self._generation:
                return False
            self._player.play(scaled, sample_rate)
        return True

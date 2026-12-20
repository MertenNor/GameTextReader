"""Plays finished speech audio (16-bit mono) through the speakers: queue clips
one after another, stop, pause and resume. No Qt/UI code here: callers hand
this service samples and it plays them on its own thread.

Windows only for now, through the system's own sound API (winmm), so no extra
audio library is needed. Another system gets its own player in this file,
nothing outside it needs to change.
"""
import queue
import sys
import threading
import time

import numpy as np

_POLL_SECONDS = 0.02

if sys.platform == "win32":
    import ctypes
    from ctypes import wintypes

    _winmm = ctypes.WinDLL("winmm")
    _WAVE_MAPPER = 0xFFFFFFFF
    _WAVE_FORMAT_PCM = 1
    _WHDR_DONE = 1

    class _WaveFormat(ctypes.Structure):
        _fields_ = [
            ("format_tag", wintypes.WORD),
            ("channels", wintypes.WORD),
            ("samples_per_second", wintypes.DWORD),
            ("bytes_per_second", wintypes.DWORD),
            ("block_align", wintypes.WORD),
            ("bits_per_sample", wintypes.WORD),
            ("extra_size", wintypes.WORD),
        ]

    class _WaveHeader(ctypes.Structure):
        pass

    _WaveHeader._fields_ = [
        ("data", ctypes.c_void_p),
        ("buffer_length", wintypes.DWORD),
        ("bytes_recorded", wintypes.DWORD),
        ("user", ctypes.c_size_t),
        ("flags", wintypes.DWORD),
        ("loops", wintypes.DWORD),
        ("next", ctypes.POINTER(_WaveHeader)),
        ("reserved", ctypes.c_size_t),
    ]

    _winmm.waveOutOpen.argtypes = [
        ctypes.POINTER(ctypes.c_void_p), wintypes.UINT, ctypes.POINTER(_WaveFormat),
        ctypes.c_size_t, ctypes.c_size_t, wintypes.DWORD,
    ]
    for _name in ("waveOutPrepareHeader", "waveOutWrite", "waveOutUnprepareHeader"):
        getattr(_winmm, _name).argtypes = [ctypes.c_void_p, ctypes.POINTER(_WaveHeader), wintypes.UINT]
    for _name in ("waveOutPause", "waveOutRestart", "waveOutReset", "waveOutClose"):
        getattr(_winmm, _name).argtypes = [ctypes.c_void_p]


class AudioPlayer:
    def __init__(self) -> None:
        self._queue: queue.Queue = queue.Queue()
        self._lock = threading.Lock()
        # Raised by stop(): clips queued before it are dropped.
        self._generation = 0
        self._device = None
        self._paused = False
        # Clips queued or playing.
        self._pending = 0
        self._thread: threading.Thread | None = None

    def play(self, samples: np.ndarray, sample_rate: int) -> None:
        """Queue 16-bit mono samples to play after whatever is playing."""
        if sys.platform != "win32":
            raise RuntimeError("Audio playback is only available on Windows")
        with self._lock:
            self._pending += 1
            generation = self._generation
            if self._thread is None:
                self._thread = threading.Thread(target=self._run, name="audio-player", daemon=True)
                self._thread.start()
        self._queue.put((generation, np.ascontiguousarray(samples, dtype=np.int16), sample_rate))

    def stop(self) -> None:
        """Cut off what's playing and drop everything queued."""
        with self._lock:
            self._generation += 1
            self._paused = False
            device = self._device
            if device is not None:
                # Also lifts a pause, so the clip ends and the next one isn't held up.
                _winmm.waveOutReset(device)

    def pause(self) -> None:
        with self._lock:
            if self._paused:
                return
            self._paused = True
            if self._device is not None:
                _winmm.waveOutPause(self._device)

    def resume(self) -> None:
        with self._lock:
            if not self._paused:
                return
            self._paused = False
            if self._device is not None:
                _winmm.waveOutRestart(self._device)

    def is_playing(self) -> bool:
        """Still playing or waiting to play (a paused clip counts)."""
        with self._lock:
            return self._pending > 0

    def _run(self) -> None:
        while True:
            generation, samples, sample_rate = self._queue.get()
            try:
                if generation == self._generation:
                    self._play_clip(generation, samples, sample_rate)
            finally:
                with self._lock:
                    self._pending -= 1

    def _play_clip(self, generation: int, samples: np.ndarray, sample_rate: int) -> None:
        if samples.size == 0:
            return
        audio_format = _WaveFormat(_WAVE_FORMAT_PCM, 1, sample_rate, sample_rate * 2, 2, 16, 0)
        device = ctypes.c_void_p()
        if _winmm.waveOutOpen(ctypes.byref(device), _WAVE_MAPPER, ctypes.byref(audio_format), 0, 0, 0) != 0:
            return  # No sound device to play on.
        buffer = ctypes.create_string_buffer(samples.tobytes())
        header = _WaveHeader(ctypes.addressof(buffer), len(buffer.raw), 0, 0, 0, 0, None, 0)
        header_size = ctypes.sizeof(header)
        try:
            with self._lock:
                if generation != self._generation:
                    return  # Stopped while this clip was starting.
                self._device = device
                if self._paused:
                    _winmm.waveOutPause(device)
            _winmm.waveOutPrepareHeader(device, ctypes.byref(header), header_size)
            _winmm.waveOutWrite(device, ctypes.byref(header), header_size)
            while not header.flags & _WHDR_DONE:
                time.sleep(_POLL_SECONDS)
        finally:
            with self._lock:
                self._device = None
            _winmm.waveOutReset(device)
            _winmm.waveOutUnprepareHeader(device, ctypes.byref(header), header_size)
            _winmm.waveOutClose(device)

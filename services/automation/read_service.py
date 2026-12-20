"""Orchestrates a single "read this area" action: preprocessing, OCR, text
filters, text replacement, then speech. No Qt/UI code here - every trigger for reading an
area (hotkey, button, future automations) goes through these same
functions, so there is exactly one place this logic lives.

Split in two on purpose: recognize() is the slow part (OCR) and is safe to
run on a background thread, so the window never freezes during a read;
speak_result() talks to the speech engine, which lives on the main thread.
"""
import logging
import time
from collections.abc import Callable
from dataclasses import dataclass, field

from PIL import Image

from services.system import status_service
from services.system.debug_log_service import debug_log
from services.ocr.image_processing_service import ImageProcessingSettings, process_image
from services.ocr.ocr_service import ENGINE_LABELS, recognize_text
from services.automation.text_filter_service import FilteredText
from services.automation.text_replacement_service import ReplacedText
from services.speech.tts_service import SPEED_DEFAULT, TtsService

NO_TEXT_MESSAGE = "No text found"


@dataclass
class ReadOptions:
    """Everything one read needs to know, gathered by whoever triggers it."""

    ocr_engine: str
    # See ocr_service.recognize_text.
    ocr_language: str | None = None
    ocr_min_confidence: int | None = None
    # None skips preprocessing (e.g. the image was already processed).
    preprocess: ImageProcessingSettings | None = None
    voice_name: str | None = None
    speed: int = SPEED_DEFAULT
    # Wait for any speech still playing instead of cutting it off.
    wait_for_current_speech: bool = False
    # Say NO_TEXT_MESSAGE when nothing was recognized, instead of silence.
    announce_empty: bool = False
    # What is said then ("" says NO_TEXT_MESSAGE).
    empty_message: str = ""
    # Cleans up the recognized text first (Text Filters).
    filter_text: Callable[[str], FilteredText] | None = None
    # Rewrites the recognized text before it's spoken (Text Replacement).
    replace_text: Callable[[str], ReplacedText] | None = None
    # Translates the text after everything else, so what is spoken is in another language
    # (None: no translation). translation_label says how, e.g. "Japanese to English".
    translate_text: Callable[[str], str] | None = None
    translation_label: str = ""
    # Text Replacement again, on the translated text, so rules written in the language it was
    # translated to work too (the first pass is on the text as it was read).
    replace_translated: Callable[[str], ReplacedText] | None = None
    # What's being read (e.g. an area's name), for the Debug Console.
    source: str = ""


@dataclass
class ReadResult:
    # What gets spoken: the recognized text after any replacement.
    text: str
    # Where replaced parts ended up within text, as (start, end).
    replaced_spans: list[tuple[int, int]] = field(default_factory=list)
    # Everything recognized had been read before ("Ignore text already
    # read"): nothing is said, not even NO_TEXT_MESSAGE.
    only_already_read: bool = False
    # When the text was translated: what was read before that, and how ("Japanese to English").
    original_text: str = ""
    translation_label: str = ""


def recognize(image: Image.Image, options: ReadOptions) -> ReadResult:
    """Preprocess, OCR, then text filters and text replacement. Safe off
    the main thread. Every step leaves a line in the log, with how long the slow ones took."""
    with status_service.working("Reading..."):
        return _recognize(image, options)


def _recognize(image: Image.Image, options: ReadOptions) -> ReadResult:
    source = options.source or "Read"
    captured = image
    logging.info(f"{source}: captured picture {image.width} by {image.height} pixels")
    if options.preprocess is not None:
        started = time.perf_counter()
        image = process_image(image, options.preprocess)
        logging.info(f"{source}: image processing done in {_ms(started)} ms")
    else:
        logging.info(f"{source}: no image processing")
    debug_log.record_image(options.source, image, captured)
    started = time.perf_counter()
    text = recognize_text(image, options.ocr_engine, options.ocr_language, options.ocr_min_confidence).strip()
    engine = ENGINE_LABELS.get(options.ocr_engine, options.ocr_engine)
    logging.info(
        f"{source}: OCR with {engine} ({options.ocr_language or 'default language'}) took {_ms(started)} ms "
        f"and found {len(text)} characters: {_preview(text)}"
    )
    return process_text(text, options)


def process_text(text: str, options: ReadOptions) -> ReadResult:
    """Text filters, text replacement and translation on text that is already known (read from a picture, or
    selected in a program). Safe off the main thread."""
    source = options.source or "Read"
    if text and options.filter_text is not None:
        filtered = options.filter_text(text)
        if filtered.only_already_read:
            logging.info(f"{source}: text filters: everything was read before, so nothing will be said")
            return ReadResult("", only_already_read=True)
        logging.info(f"{source}: text filters: {_change(text, filtered.text)}")
        text = filtered.text
    spans: list[tuple[int, int]] = []
    if text and options.replace_text is not None:
        replaced = options.replace_text(text)
        logging.info(f"{source}: text replacement: {len(replaced.spans)} change(s), {_change(text, replaced.text)}")
        text, spans = replaced.text, replaced.spans
    if text.strip() and options.translate_text is not None:
        return _translated(text, spans, options)
    return ReadResult(text, spans)


def _translated(text: str, spans: list[tuple[int, int]], options: ReadOptions) -> ReadResult:
    """The text translated. When that can't be done the text is read as it is, so a missing
    language file never leaves the reader in silence."""
    source = options.source or "Read"
    started = time.perf_counter()
    try:
        with status_service.working("Translating..."):
            translated = options.translate_text(text)
    except Exception as error:  # noqa: BLE001 - whatever went wrong, the text is still read
        logging.warning(f"{source}: translation ({options.translation_label}) failed, so the text is read as it is: {error}")
        return ReadResult(text, spans)
    logging.info(
        f"{source}: translation ({options.translation_label}) took {_ms(started)} ms: {_change(text, translated)}, "
        f"{_preview(translated)}"
    )
    spans: list[tuple[int, int]] = []
    if translated.strip() and options.replace_translated is not None:
        replaced = options.replace_translated(translated)
        logging.info(
            f"{source}: text replacement on the translation: {len(replaced.spans)} change(s), {_change(translated, replaced.text)}"
        )
        translated, spans = replaced.text, replaced.spans
    # The positions of what the first pass replaced mean nothing in the translated text.
    return ReadResult(translated, spans, original_text=text, translation_label=options.translation_label)


def _ms(started: float) -> int:
    return round((time.perf_counter() - started) * 1000)


def _change(before: str, after: str) -> str:
    """How a step changed the text, in a few words."""
    if before == after:
        return "no change"
    return f"{len(before)} characters became {len(after)}"


def _preview(text: str, limit: int = 200) -> str:
    """text for the log, on one line and cut short if long."""
    if not text:
        return "no text"
    one_line = " / ".join(text.splitlines())
    return repr(one_line if len(one_line) <= limit else one_line[:limit] + "...")


def speak_result(result: ReadResult, tts_service: TtsService, options: ReadOptions) -> None:
    if result.only_already_read:
        return
    message = options.empty_message.strip() or NO_TEXT_MESSAGE
    spoken = result.text if result.text.strip() else (message if options.announce_empty else "")
    if not result.text.strip():
        logging.info(f"{options.source or 'Read'}: no text, so {'saying ' + repr(message) if spoken else 'nothing is said'}")
    speak_text(
        tts_service,
        spoken,
        options.voice_name,
        interrupt=not options.wait_for_current_speech,
        speed=options.speed,
    )


def read_image(image: Image.Image, tts_service: TtsService, options: ReadOptions) -> ReadResult:
    """recognize() then speak_result(), in one blocking call - for quick
    one-off reads where a short wait is fine."""
    result = recognize(image, options)
    speak_result(result, tts_service, options)
    return result


def stop_reading(tts_service: TtsService) -> None:
    """Cut off whatever is being read, and anything waiting to be read
    after it. Every way of stopping (hotkey, button, automation) calls this."""
    try:
        tts_service.stop()
    except RuntimeError:
        pass  # No speech engine on this platform, so nothing is playing.


def toggle_pause(tts_service: TtsService) -> None:
    """Pause what's being read, or continue it if it's paused. Nothing
    being read: nothing happens."""
    try:
        if tts_service.is_paused:
            tts_service.resume()
        elif tts_service.is_speaking():
            tts_service.pause()
    except RuntimeError:
        pass  # No speech engine on this platform.


def speak_text(
    tts_service: TtsService,
    text: str,
    voice_name: str | None = None,
    interrupt: bool = True,
    speed: int = SPEED_DEFAULT,
) -> None:
    """Speak already-known text (a fresh read, or a replay from the scan
    history) in the given voice. Blank text does nothing."""
    if not text.strip():
        return
    if voice_name is not None:
        tts_service.set_voice(voice_name)
    logging.info(f"Speaking {len(text)} characters with {voice_name or 'the current voice'} at {speed}%")
    tts_service.speak(text, interrupt=interrupt, speed=speed)

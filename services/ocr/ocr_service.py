"""OCR text extraction from a captured image. No Qt/UI code here: callers
hand this service a PIL image and an engine id, and get back recognized
text.
"""
import asyncio
import io
import logging
import os
import sys
import threading
from dataclasses import dataclass

from PIL import Image

from constants import OCR_MODELS_DIR
from services.addons import addon_service
from services.ocr import online_ocr, tesseract_service

WINDOWS_OCR = "windows_ocr"
RAPID_OCR = "rapid_ocr"
TESSERACT_OCR = "tesseract_ocr"

# The RapidOCR add-on (see addon_service): its libraries live in the add-ons folder.
RAPID_OCR_ADDON_ID = "rapidocr"


def available_engines() -> list[str]:
    """The engines that can be used right now, so the UI never has to know or care
    which OS it's running on - it just lists whatever this returns. Windows OCR
    is built into Windows; RapidOCR is there once its add-on is installed."""
    engines = [WINDOWS_OCR] if sys.platform == "win32" else []
    if addon_service.installed_version(RAPID_OCR_ADDON_ID) is not None:
        engines.append(RAPID_OCR)
    # Tesseract is a program installed on the computer by itself: it is there once it is found.
    if tesseract_service.find_exe() is not None:
        engines.append(TESSERACT_OCR)
    # The ones that send the picture to another computer are there only once the user has set one up.
    return engines + online_ocr.available_engines()


def is_online(engine: str | None) -> bool:
    """Whether an engine reads a picture by sending it somewhere else (Ollama's vision model is the
    user's own program on this computer, but is slow and heavy in the same way)."""
    return engine in online_ocr.ENGINES


def is_ai(engine: str | None) -> bool:
    """Whether an engine is an AI model, which is paid by what it looks at."""
    return engine in online_ocr.AI_ENGINES


def unload(engine: str) -> None:
    """Lets go of an engine's loaded models (when its add-on is removed)."""
    if engine == RAPID_OCR:
        with _rapid_lock:
            _rapid_engines.clear()

ENGINE_LABELS: dict[str, str] = {
    WINDOWS_OCR: "Windows OCR",
    RAPID_OCR: "RapidOCR",
    TESSERACT_OCR: "Tesseract",
    **online_ocr.LABELS,
}

# RapidOCR's settings. Its defaults scale every image up until the short
# side is 736 pixels and check each line for upside-down text; for small
# game captures that made reads 5-10x slower and split words apart
# ("Quest I" + "t Updated"). Measured, not guessed: on typical game text
# boxes these settings took reads from 1.2-1.9 s down to 0.05-0.4 s with
# every test line read correctly.
_RAPID_OCR_PARAMS = {
    "Det.limit_type": "max",
    "Det.limit_side_len": 960,
    "Global.use_cls": False,
    "Global.log_level": "error",
}
# One loaded engine per RapidOCR language (loading takes seconds).
_rapid_engines: dict[str, object] = {}
# One read at a time: reads and Detection Areas' text checks can come from
# different threads, and loading the engine twice would waste seconds.
_rapid_lock = threading.Lock()

# Where downloaded RapidOCR language models are kept.
RAPID_MODELS_DIR = OCR_MODELS_DIR


@dataclass(frozen=True)
class RapidLanguage:
    id: str
    name: str
    # RapidOCR's names for the model: its language and model version.
    lang_type: str = ""
    version: str = ""
    # The model's own version, when it's older than the version it's
    # listed under (Traditional Chinese's PP-OCRv3 model is listed under
    # PP-OCRv4).
    model_version: str = ""

    @property
    def model_key(self) -> str:
        return f"{self.lang_type}_{self.model_version or self.version}_rec_mobile"


# The built-in model needs no download; the rest are downloaded once, when
# first picked. Newest model version RapidOCR has for each language.
RAPID_LANGUAGES = [
    RapidLanguage("built_in", "English and Chinese"),
    RapidLanguage("cyrillic", "Cyrillic (Russian, Ukrainian, Serbian...)", "cyrillic", "PP-OCRv5"),
    RapidLanguage("greek", "Greek", "el", "PP-OCRv5"),
    RapidLanguage("korean", "Korean", "korean", "PP-OCRv5"),
    RapidLanguage("japanese", "Japanese", "japan", "PP-OCRv4"),
    RapidLanguage("traditional_chinese", "Traditional Chinese", "chinese_cht", "PP-OCRv4", "PP-OCRv3"),
    RapidLanguage("arabic", "Arabic", "arabic", "PP-OCRv5"),
    RapidLanguage("devanagari", "Hindi and other Devanagari", "devanagari", "PP-OCRv5"),
    RapidLanguage("thai", "Thai", "th", "PP-OCRv5"),
    RapidLanguage("tamil", "Tamil", "ta", "PP-OCRv5"),
    RapidLanguage("telugu", "Telugu", "te", "PP-OCRv5"),
    RapidLanguage("kannada", "Kannada", "ka", "PP-OCRv4"),
]
_RAPID_LANGUAGES_BY_ID = {language.id: language for language in RAPID_LANGUAGES}

_RECOGNIZE_TIMEOUT_SECONDS = 15

# Windows OCR reliably misses small text: a captured region shorter than
# this (in pixels) gets upscaled first. Confirmed directly, not guessed - a
# real 40px-tall captured region ("Explorer") returned '' every time, while
# the exact same pixels scaled up 3x returned 'Explorer' every time. Many
# game text boxes/UI labels are captured this small, so this isn't an edge
# case to skip.
_MIN_OCR_HEIGHT = 120
_MAX_UPSCALE = 4


# Engines that report how sure they are about each piece of text, so
# unsure pieces can be left out (see recognize_text's min_confidence).
ENGINES_WITH_CONFIDENCE = {RAPID_OCR}

RAPID_OCR_BUILT_IN = "built_in"
MIN_CONFIDENCE_DEFAULT = 60


def languages(engine: str) -> list[tuple[str, str]]:
    """The languages engine can read right now, as (id, name) pairs.
    Windows OCR: the language packs installed in Windows. RapidOCR: its
    built-in model plus any downloaded ones (see ocr_language_packs)."""
    if engine == WINDOWS_OCR:
        return _windows_ocr_languages()
    if engine == RAPID_OCR:
        return [(language.id, language.name) for language in RAPID_LANGUAGES if not needs_download(engine, language.id)]
    if engine == TESSERACT_OCR:
        return tesseract_service.languages()
    if engine in online_ocr.ENGINES:
        return online_ocr.languages(engine)
    return []


def needs_download(engine: str, language: str | None) -> bool:
    """Whether language has to be downloaded before engine can use it."""
    if engine != RAPID_OCR or not language or language == RAPID_OCR_BUILT_IN:
        return False
    rapid_language = _RAPID_LANGUAGES_BY_ID.get(language)
    return rapid_language is not None and not os.path.exists(_rapid_model_path(rapid_language))


def _rapid_model_path(language: RapidLanguage) -> str:
    return os.path.join(RAPID_MODELS_DIR, f"{language.model_key}.onnx")


def forget_language(engine: str, language: str) -> None:
    """Drop the loaded engine for language (e.g. before deleting its
    files), so the next read loads it fresh or falls back."""
    if engine == RAPID_OCR:
        with _rapid_lock:
            _rapid_engines.pop(language, None)


def rapid_model_path(language_id: str) -> str:
    """Where a downloaded RapidOCR language's model file is kept."""
    return _rapid_model_path(_RAPID_LANGUAGES_BY_ID[language_id])


def rapid_model_source(language_id: str) -> tuple[str, str]:
    """Download address and checksum, from the model list that ships with
    the installed RapidOCR, so they always match its version."""
    import rapidocr
    import yaml

    language = _RAPID_LANGUAGES_BY_ID[language_id]

    models_file = os.path.join(os.path.dirname(rapidocr.__file__), "default_models.yaml")
    with open(models_file, encoding="utf-8") as handle:
        models = yaml.safe_load(handle)
    entry = models["onnxruntime"][language.version]["rec"][language.model_key]
    return entry["model_dir"], entry["SHA256"]


def recognize_text(
    image: Image.Image,
    engine: str,
    language: str | None = None,
    min_confidence: int | None = None,
) -> str:
    """language: an id from languages(engine); None uses the default.
    min_confidence: leave out text the engine is less sure about than this
    (0-100), for engines in ENGINES_WITH_CONFIDENCE; None keeps everything."""
    if engine == WINDOWS_OCR:
        return _recognize_windows_ocr(image, language)
    if engine == RAPID_OCR:
        if RAPID_OCR not in available_engines():
            raise RuntimeError("RapidOCR isn't installed. Get it in Add-ons.")
        return _recognize_rapid_ocr(image, language, min_confidence)
    if engine == TESSERACT_OCR:
        return tesseract_service.recognize(image, language)
    if engine in online_ocr.ENGINES:
        return online_ocr.recognize(engine, image, language)
    raise ValueError(f"Unknown OCR engine: {engine}")


def prepare(engine: str, language: str | None = None) -> None:
    """Load engine in the background now, so the first read isn't slow
    (RapidOCR takes a few seconds to load). Safe to call any time."""
    if engine == RAPID_OCR and not needs_download(engine, language):
        threading.Thread(target=_prepare_rapid_ocr, args=(language,), daemon=True).start()


def _prepare_rapid_ocr(language: str | None) -> None:
    try:
        _rapid_ocr_engine(language)
    except Exception:  # noqa: BLE001 - a head start that fails (a damaged add-on, say) is left for the real read to report
        logging.getLogger(__name__).debug("Couldn't get RapidOCR ready", exc_info=True)


def _rapid_ocr_engine(language: str | None):
    """The loaded engine for language. A language that isn't downloaded
    (or isn't known) uses the built-in model."""
    rapid_language = _RAPID_LANGUAGES_BY_ID.get(language or RAPID_OCR_BUILT_IN)
    if rapid_language is None or needs_download(RAPID_OCR, rapid_language.id):
        rapid_language = _RAPID_LANGUAGES_BY_ID[RAPID_OCR_BUILT_IN]
    with _rapid_lock:
        if rapid_language.id not in _rapid_engines:
            from rapidocr import LangRec, ModelType, OCRVersion, RapidOCR

            logging.getLogger("RapidOCR").setLevel(logging.ERROR)
            params = dict(_RAPID_OCR_PARAMS)
            if rapid_language.id != RAPID_OCR_BUILT_IN:
                params.update({
                    "Rec.lang_type": LangRec(rapid_language.lang_type),
                    "Rec.ocr_version": OCRVersion(rapid_language.version),
                    "Rec.model_type": ModelType.MOBILE,
                    "Rec.model_path": _rapid_model_path(rapid_language),
                })
            _rapid_engines[rapid_language.id] = RapidOCR(params=params)
        return _rapid_engines[rapid_language.id]


def _recognize_rapid_ocr(image: Image.Image, language: str | None, min_confidence: int | None) -> str:
    import numpy as np

    engine = _rapid_ocr_engine(language)
    with _rapid_lock:
        result = engine(np.asarray(image.convert("RGB")))
    if not result.txts:
        return ""
    pieces = list(zip(result.txts, result.boxes, result.scores))
    if min_confidence is not None:
        pieces = [piece for piece in pieces if piece[2] * 100 >= min_confidence]
    return "\n".join(_join_into_lines([p[0] for p in pieces], [p[1] for p in pieces]))


def _join_into_lines(texts: list[str], boxes: list) -> list[str]:
    """RapidOCR finds text pieces with their boxes (4 corner points); pieces
    side by side on the same line are joined, left to right, and lines
    come out top to bottom."""
    pieces = []
    for text, box in zip(texts, boxes):
        ys = [point[1] for point in box]
        xs = [point[0] for point in box]
        pieces.append((min(ys), max(ys), min(xs), text))
    pieces.sort()
    lines: list[list[tuple]] = []
    for piece in pieces:
        top, bottom = piece[0], piece[1]
        if lines:
            last = lines[-1]
            last_top = min(p[0] for p in last)
            last_bottom = max(p[1] for p in last)
            overlap = min(bottom, last_bottom) - max(top, last_top)
            # Same line: overlapping by at least half the smaller height.
            if overlap >= 0.5 * min(bottom - top, last_bottom - last_top):
                last.append(piece)
                continue
        lines.append([piece])
    return [" ".join(p[3] for p in sorted(line, key=lambda p: p[2])) for line in lines]


def _windows_ocr_languages() -> list[tuple[str, str]]:
    if sys.platform != "win32":
        return []
    result: list[tuple[str, str]] = []

    def run_in_thread() -> None:
        # Same fresh-thread reason as in _recognize_windows_ocr below.
        from winsdk.windows.media.ocr import OcrEngine

        result.extend((lang.language_tag, lang.display_name) for lang in OcrEngine.available_recognizer_languages)

    thread = threading.Thread(target=run_in_thread, daemon=True)
    thread.start()
    thread.join(_RECOGNIZE_TIMEOUT_SECONDS)
    return result


def _recognize_windows_ocr(image: Image.Image, language: str | None = None) -> str:
    if sys.platform != "win32":
        raise RuntimeError("Windows OCR is only available on Windows")

    if image.height < _MIN_OCR_HEIGHT:
        scale = min(_MAX_UPSCALE, -(-_MIN_OCR_HEIGHT // image.height))  # ceil division
        image = image.resize((image.width * scale, image.height * scale), Image.Resampling.LANCZOS)

    buffer = io.BytesIO()
    image.convert("RGB").save(buffer, format="PNG")
    image_bytes = buffer.getvalue()

    # Run on a fresh, dedicated thread rather than just asyncio.run() on the
    # caller's own thread. If anything else in the process (e.g.
    # services/speech/tts_service.py's SAPI object, via pywin32) has already
    # initialized COM as STA on the calling thread, WinRT's async OCR calls
    # hang forever waiting on a message-pump delivery that never happens -
    # confirmed by reproducing the hang standalone (Dispatch("SAPI.SpVoice")
    # followed by an OCR call on the same thread) before landing this fix. A
    # brand new thread has no COM state yet, sidestepping the conflict.
    result: dict[str, object] = {}

    def run_in_thread() -> None:
        try:
            result["text"] = asyncio.run(_recognize_async(image_bytes, language))
        except Exception as error:  # noqa: BLE001 - re-raised on the caller's thread below
            result["error"] = error

    thread = threading.Thread(target=run_in_thread, daemon=True)
    thread.start()
    thread.join(_RECOGNIZE_TIMEOUT_SECONDS)

    if thread.is_alive():
        raise TimeoutError("Windows OCR did not respond in time")
    if "error" in result:
        raise result["error"]
    return result["text"]


async def _recognize_async(image_bytes: bytes, language: str | None) -> str:
    from winsdk.windows.globalization import Language
    from winsdk.windows.graphics.imaging import BitmapDecoder
    from winsdk.windows.media.ocr import OcrEngine
    from winsdk.windows.storage.streams import DataWriter, InMemoryRandomAccessStream

    stream = InMemoryRandomAccessStream()
    writer = DataWriter(stream)
    writer.write_bytes(image_bytes)
    await writer.store_async()
    await writer.flush_async()
    stream.seek(0)

    decoder = await BitmapDecoder.create_async(stream)
    bitmap = await decoder.get_software_bitmap_async()

    engine = None
    if language:
        # A language that's no longer installed falls back to the default.
        engine = OcrEngine.try_create_from_language(Language(language))
    if engine is None:
        engine = OcrEngine.try_create_from_user_profile_languages()
    if engine is None:
        raise RuntimeError(
            "No OCR language pack installed - add one under "
            "Windows Settings > Time & Language > Language & region"
        )

    result = await engine.recognize_async(bitmap)
    return result.text

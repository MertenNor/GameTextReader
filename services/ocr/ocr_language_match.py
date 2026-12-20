"""Whether an OCR engine's language fits the language being translated from. No Qt/UI code here: callers give
an engine, the language code of the text being translated (as the translation settings name it) and the OCR language
now chosen, and get back what to do about it."""
from dataclasses import dataclass

from services.ocr import ocr_language_packs, ocr_service, tesseract_files

# The answers.
OK = "ok"  # The OCR language is the one for that language.
CHANGE = "change"  # Another installed OCR language is the one for it.
MISSING = "missing"  # No installed OCR language is: it has to be downloaded (or the engine has none).
UNKNOWN = "unknown"  # Nothing to compare: the engine has no language, or the language isn't known.


@dataclass(frozen=True)
class Match:
    kind: str
    # For CHANGE: the OCR language to change to. For MISSING: the language that is wanted, by name.
    language_id: str = ""
    language_name: str = ""
    # The OCR language now in use, by name.
    current_name: str = ""
    # For MISSING: whether this engine has a language pack to download for it.
    downloadable: bool = False


_ALIASES = {"no": "nb", "nn": "nb", "iw": "he", "in": "id"}

# Tesseract's file name for each language.
_TESSERACT = {
    "en": "eng", "nb": "nor", "sv": "swe", "da": "dan", "fi": "fin", "is": "isl", "de": "deu", "nl": "nld",
    "fr": "fra", "es": "spa", "it": "ita", "pt": "por", "ca": "cat", "pl": "pol", "cs": "ces", "sk": "slk",
    "sl": "slv", "hr": "hrv", "sr": "srp", "hu": "hun", "ro": "ron", "bg": "bul", "uk": "ukr", "ru": "rus",
    "el": "ell", "tr": "tur", "he": "heb", "ar": "ara", "fa": "fas", "hi": "hin", "bn": "ben", "ta": "tam",
    "te": "tel", "th": "tha", "vi": "vie", "id": "ind", "ms": "msa", "ja": "jpn", "ko": "kor", "zh": "chi_sim",
    "zh-tw": "chi_tra", "et": "est", "lv": "lav", "lt": "lit", "af": "afr", "eu": "eus", "gl": "glg", "ga": "gle",
}

# RapidOCR's model for each language. The built-in one is made for English and Chinese: it leaves out or misreads
# the letters other Latin-script languages add (like the Norwegian å, ø and æ), so those count as missing.
_RAPID_BUILT_IN = ("en", "zh")
_RAPID_OTHER = {
    "ru": "cyrillic", "uk": "cyrillic", "bg": "cyrillic", "sr": "cyrillic", "be": "cyrillic", "mk": "cyrillic",
    "el": "greek", "ko": "korean", "ja": "japanese", "zh-tw": "traditional_chinese", "ar": "arabic", "fa": "arabic",
    "ur": "arabic", "hi": "devanagari", "mr": "devanagari", "ne": "devanagari", "th": "thai", "ta": "tamil",
    "te": "telugu", "kn": "kannada",
}


def base_of(code: str) -> str:
    """The plain language code: "nb", "pt", "zh" (or "zh-tw" for traditional Chinese), from whatever the lists
    use ("no", "ace_arab", "zh-CN", "zt")."""
    lower = code.lower().replace("_", "-")
    if lower in ("zt", "zh-tw", "zh-hk", "zh-hant", "yue"):
        return "zh-tw"
    base = lower.split("-")[0]
    return _ALIASES.get(base, base)


def _engine_language_ids(engine: str) -> list[tuple[str, str]]:
    return ocr_service.languages(engine)


def _name_of(pairs: list[tuple[str, str]], language_id: str | None) -> str:
    return next((name for found, name in pairs if found == language_id), language_id or "")


def evaluate(engine: str | None, source_code: str, current: str | None) -> Match:
    """What the OCR language should be for text in source_code, for this engine. current is the OCR language
    chosen for it (None: its default)."""
    if not engine or not source_code or ocr_service.is_online(engine):
        return Match(UNKNOWN)
    base = base_of(source_code)
    installed = _engine_language_ids(engine)
    installed_ids = [language_id for language_id, _ in installed]

    if engine == ocr_service.WINDOWS_OCR:
        fits = [language_id for language_id, _ in installed if base_of(language_id) == base]
        default = installed_ids[0] if installed_ids else None
        in_use = current if current in installed_ids else default
        offered = any(base_of(tag) == base for tag in ocr_language_packs.WINDOWS_OCR_LANGUAGE_TAGS)
        wanted_name = ""
        if fits:
            wanted_name = _name_of(installed, fits[0])
        if in_use in fits:
            return Match(OK)
        if fits:
            return Match(CHANGE, fits[0], wanted_name, _name_of(installed, in_use))
        return Match(MISSING, "", "", _name_of(installed, in_use), downloadable=offered)

    if engine == ocr_service.TESSERACT_OCR:
        wanted = _TESSERACT.get(base)
        if wanted is None:
            return Match(UNKNOWN)
        default = "eng" if "eng" in installed_ids else (installed_ids[0] if installed_ids else None)
        in_use = current if current in installed_ids else default
        if in_use == wanted:
            return Match(OK)
        if wanted in installed_ids:
            return Match(CHANGE, wanted, _name_of(installed, wanted), _name_of(installed, in_use))
        return Match(MISSING, wanted, "", _name_of(installed, in_use), downloadable=wanted in tesseract_files.BY_CODE)

    if engine == ocr_service.RAPID_OCR:
        wanted = ocr_service.RAPID_OCR_BUILT_IN if base in _RAPID_BUILT_IN else _RAPID_OTHER.get(base)
        in_use = current if current in installed_ids else ocr_service.RAPID_OCR_BUILT_IN
        if wanted is None:
            # RapidOCR has no model for it at all.
            return Match(MISSING, "", "", _name_of(installed, in_use), downloadable=False)
        if in_use == wanted:
            return Match(OK)
        if wanted in installed_ids:
            return Match(CHANGE, wanted, _name_of(installed, wanted), _name_of(installed, in_use))
        name = next((language.name for language in ocr_service.RAPID_LANGUAGES if language.id == wanted), wanted)
        return Match(MISSING, wanted, name, _name_of(installed, in_use), downloadable=True)

    return Match(UNKNOWN)

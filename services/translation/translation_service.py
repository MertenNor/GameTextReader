"""Translating text from one language to another. No Qt/UI code here: callers ask for the
languages, download the language files they need, and hand translate() a text. The
offline translators are add-ons (services/addons/addon_service.py); their language files are
downloaded one pair of languages at a time into this app's data folder, and two languages
with no file between them are translated through English. Google Translate is the one
online translator: it needs a key from Google, and the text it translates is sent to Google.

Both translators here (Argos Translate and Opus-MT) run on CTranslate2 and SentencePiece,
which are small, so this runs them directly instead of the Argos Translate library, which
needs a machine-learning toolkit many times the size of the rest of the app. Argos's
language files are ready to run; Opus-MT's are the university's original files, which are
converted to the CTranslate2 form once, right after they're downloaded.
"""
import hashlib
import json
import logging
import os
import re
import shutil
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from collections.abc import Callable
from dataclasses import dataclass, field

from constants import TRANSLATION_DIR
from services.addons import addon_service
from services.system import web
from services.translation import ai_translators, argos_files, google_languages, m2m_languages, nllb_languages, online_languages, online_translators, opus_files
from services.system import folders
from services.translation.translation_error import TranslationError
from services.translation.translation_pairs import LanguagePair

ENGINE_ARGOS = "argos"
ENGINE_OPUS = "opus"
ENGINE_NLLB = "nllb"
ENGINE_M2M = "m2m100"
ENGINE_GOOGLE = "google"
ENGINE_DEEPL = "deepl"
ENGINE_MICROSOFT = "microsoft"
# The AI translators: OpenAI, Gemini and Claude over the internet, and Ollama on this computer.
ENGINE_OPENAI = "openai"
ENGINE_GEMINI = "gemini"
ENGINE_CLAUDE = "claude"
ENGINE_OLLAMA = "ollama"
# Chosen when the user turned the translator off: no translator is in use, whatever is installed.
ENGINE_NONE = "none"
AI_ENGINES = (ENGINE_OPENAI, ENGINE_GEMINI, ENGINE_CLAUDE, ENGINE_OLLAMA)
# The translators that send the text over the internet.
ONLINE_ENGINES = (ENGINE_GOOGLE, ENGINE_DEEPL, ENGINE_MICROSOFT, ENGINE_OPENAI, ENGINE_GEMINI, ENGINE_CLAUDE)
# The ones that run a model on this computer and so have speed settings.
MODEL_ENGINES = (ENGINE_ARGOS, ENGINE_OPUS, ENGINE_NLLB, ENGINE_M2M)
# The translators with one model or service for every pair of languages: no language files to download.
ONE_MODEL_ENGINES = (ENGINE_NLLB, ENGINE_M2M)
# The translator add-on each engine comes from.
ENGINE_ADDONS = {ENGINE_ARGOS: "argos", ENGINE_OPUS: "opusmt", ENGINE_NLLB: "nllb", ENGINE_M2M: "m2m100"}
ENGINE_LABELS = {
    ENGINE_ARGOS: "Argos Translate",
    ENGINE_OPUS: "Opus-MT",
    ENGINE_NLLB: "NLLB-200",
    ENGINE_M2M: "M2M100",
    ENGINE_GOOGLE: "Google Translate (Online)",
    ENGINE_DEEPL: "DeepL (Online)",
    ENGINE_MICROSOFT: "Microsoft Translator (Online)",
    ENGINE_OPENAI: "OpenAI (Online)",
    ENGINE_GEMINI: "Gemini (Online)",
    ENGINE_CLAUDE: "Claude (Online)",
    ENGINE_OLLAMA: "Ollama (On this computer)",
}
# The languages of the translators that have one list for every pair: (this app's code, name, its own code).
_LANGUAGE_LISTS = {
    ENGINE_NLLB: nllb_languages.LANGUAGES,
    ENGINE_M2M: m2m_languages.LANGUAGES,
    ENGINE_GOOGLE: google_languages.LANGUAGES,
    ENGINE_DEEPL: online_languages.DEEPL,
    ENGINE_MICROSOFT: online_languages.MICROSOFT,
    # An AI model translates any language it knows: the list is the one of Google's, which the app
    # names the same way everywhere.
    **{engine: google_languages.LANGUAGES for engine in AI_ENGINES},
}
ENGINE_PAIRS = {ENGINE_ARGOS: argos_files.PAIRS, ENGINE_OPUS: opus_files.PAIRS}
_DATA_URLS = {ENGINE_ARGOS: argos_files.DATA_URL, ENGINE_OPUS: opus_files.DATA_URL}

# Languages with no pair between them are translated through this one.
PIVOT = "en"
# Each translator keeps its language files in a folder of its own in here.
FOLDER = TRANSLATION_DIR
_READY_FILE = "ready"
# What of an Argos language file is kept; the rest (a sentence-splitting model) isn't used.
_KEPT_FILES = ("metadata.json", "sentencepiece.model")
_KEPT_FOLDER = "model/"
# What of an Opus-MT language file is needed to make it ready to use.
_OPUS_NEEDED = ("decoder.yml", "source.spm", "target.spm")
_OPUS_SUFFIXES = (".npz", ".yml", ".vocab")
_DOWNLOAD_CHUNK = 64 * 1024
_LOADED_AT_ONCE = 2
_SPACE_MARK = chr(0x2581)
# Ends of sentences, with or without a space after (Chinese and Japanese have none).
_SENTENCE_END = re.compile(r"(?<=[.!?])\s+|(?<=[。！？])|\n+")
# A sentence this long (in characters) is also cut after its commas: the models are taught on
# short sentences, and given a long one with commas they can translate just part of it.
_LONG_SENTENCE = 50
# The parts a long sentence is cut into are joined until each is at least this long.
_MIN_PART = 20
_CLAUSE_END = re.compile(r"(?<=[,;:，、；：])\s*")

log = logging.getLogger(__name__)


@dataclass
class TranslationSettings:
    """What the translation settings choose. Kept here so every read area sees the same."""

    engine: str | None = None
    # Translate everything that is read, whatever each area says.
    # The languages used unless an area names its own (language codes; "" is not chosen yet).
    from_code: str = ""
    to_code: str = "en"
    # How each translator runs, by translator.
    speeds: dict = field(default_factory=dict)
    # What the text is (a game menu, a story), told to an AI translator to help it choose words.
    hint: str = ""


@dataclass
class Speed:
    """How one translator runs: where, how precisely, and how hard it tries."""

    # "cpu" (the processor) or "auto" (the graphics card when the computer has one).
    device: str = "cpu"
    # "auto", "int8" (faster) or "float32" (standard).
    precision: str = "auto"
    # How many possible translations are weighed: more is better and slower.
    beam_size: int = 4


settings = TranslationSettings()


def speed(translator: str | None = None) -> Speed:
    """The speed settings of a translator (the one in use when none is named)."""
    return settings.speeds.setdefault(translator or engine() or "", Speed())


# -- engines and languages ------------------------------------------------------------


def available_engines() -> list[str]:
    """The translators that are installed (or, for the online ones, have a key) and can be used."""
    engines = [engine for engine, addon in ENGINE_ADDONS.items() if addon_service.installed_version(addon) is not None]
    return engines + [service for service in (*ONLINE_ENGINES, ENGINE_OLLAMA) if online_translators.key(service)]


def is_online(translator: str | None = None) -> bool:
    """Whether a translator (the one in use when none is named) sends the text over the internet."""
    return (translator or engine()) in ONLINE_ENGINES


def is_ai(translator: str | None = None) -> bool:
    """Whether a translator is an AI model, which can be told what the text is."""
    return (translator or engine()) in AI_ENGINES


def uses_speed_settings(translator: str | None = None) -> bool:
    """Whether a translator runs a model on this computer, which can be made faster or better."""
    return (translator or engine()) in MODEL_ENGINES


def has_language_list(translator: str | None = None) -> bool:
    """Whether a translator has one list of languages for every pair, where the others have a file for each pair."""
    return (translator or engine()) in _LANGUAGE_LISTS


def needs_language_files(translator: str | None = None) -> bool:
    """Whether a translator works with language files that are downloaded one pair at a time."""
    translator = translator or engine()
    return translator is not None and translator not in _LANGUAGE_LISTS


def is_available() -> bool:
    """Whether translating is on: a translator is installed and not disabled."""
    return engine() is not None


def engine() -> str | None:
    """The translator in use: the one chosen if it's installed, else the first that is. None when there is none, or
    the user disabled it."""
    if settings.engine == ENGINE_NONE:
        return None
    engines = available_engines()
    return settings.engine if settings.engine in engines else (engines[0] if engines else None)


def pairs(translator: str | None = None) -> tuple[LanguagePair, ...]:
    """The language files of a translator (the one in use when none is named)."""
    translator = translator or engine()
    return ENGINE_PAIRS.get(translator, ()) if translator else ()


_language_names: dict[str, str] | None = None


def _names() -> dict[str, str]:
    """Every language any translator has files for, code to name. Worked out once: the lists don't change
    while the app runs, and the screens ask for a name many thousands of times."""
    global _language_names
    if _language_names is None:
        names: dict[str, str] = {}
        for translator_pairs in ENGINE_PAIRS.values():
            for pair in translator_pairs:
                names.setdefault(pair.from_code, pair.from_name)
                names.setdefault(pair.to_code, pair.to_name)
        for table in _LANGUAGE_LISTS.values():
            for code, name, _ in table:
                names.setdefault(code, name)
        _language_names = names
    return _language_names


def languages() -> list[tuple[str, str]]:
    """Every language any translator has files for, as (code, name), by name."""
    return sorted(_names().items(), key=lambda item: item[1])


def language_name(code: str) -> str:
    return _names().get(code, code)


def route(source: str, target: str) -> list[LanguagePair] | None:
    """The language files that translating needs, in the order they're used: one, or two
    when it goes through English. [] for the same language, None when it can't be done."""
    if source == target:
        return []
    if has_language_list():
        # Nothing to download for a pair: it translates any of its languages to any other.
        codes = {code for code, _, _ in _LANGUAGE_LISTS[engine()]}
        return [] if source in codes and target in codes else None
    by_languages = {(pair.from_code, pair.to_code): pair for pair in pairs()}
    if (source, target) in by_languages:
        return [by_languages[source, target]]
    first, second = by_languages.get((source, PIVOT)), by_languages.get((PIVOT, target))
    return [first, second] if first and second else None


def pair_folder(pair: LanguagePair) -> str:
    return os.path.join(FOLDER, pair.engine, pair.code)


def is_downloaded(pair: LanguagePair) -> bool:
    return os.path.exists(os.path.join(pair_folder(pair), _READY_FILE))


def missing(source: str, target: str) -> list[LanguagePair]:
    """The files translating needs that aren't downloaded yet."""
    return [pair for pair in route(source, target) or [] if not is_downloaded(pair)]


# What usable() found, with the translator and when: asked for many times while the pages are made, and looking
# at every language file on disk each time is slow. Forgotten after a download or a removal.
_USABLE_KEPT_SECONDS = 2.0
_usable_kept: tuple[str | None, float, set[tuple[str, str]]] | None = None


def usable() -> set[tuple[str, str]]:
    """The (from, to) language codes that can be translated right now: the ones with a
    downloaded file, and the ones that go through English with both of its files downloaded."""
    global _usable_kept
    now = time.monotonic()
    if _usable_kept is not None and _usable_kept[0] == engine() and now - _usable_kept[1] < _USABLE_KEPT_SECONDS:
        return set(_usable_kept[2])
    found = _find_usable()
    _usable_kept = (engine(), now, found)
    return set(found)


def _find_usable() -> set[tuple[str, str]]:
    if has_language_list():
        codes = [code for code, _, _ in _LANGUAGE_LISTS[engine()]]
        return {(source, target) for source in codes for target in codes if source != target}
    done = {(pair.from_code, pair.to_code) for pair in pairs() if is_downloaded(pair)}
    through_pivot = {
        (source, target)
        for source, middle in done
        for other, target in done
        if middle == PIVOT == other and source != target
    }
    return done | through_pivot


def _forget_usable() -> None:
    global _usable_kept
    _usable_kept = None


def available_sources() -> list[tuple[str, str]]:
    """The languages that can be translated from now, as (code, name), by name."""
    return sorted(((code, language_name(code)) for code in {code for code, _ in usable()}), key=lambda item: item[1])


def available_targets(source: str = "") -> list[tuple[str, str]]:
    """The languages that can be translated to now (from `source`, or from any when none), as (code, name)."""
    return sorted(
        ((target, language_name(target)) for target in {target for origin, target in usable() if not source or origin == source}),
        key=lambda item: item[1],
    )


def choose(area_translates: bool, area_from: str = "", area_to: str = "") -> tuple[str, str] | None:
    """The (from, to) language codes one read translates with, or None when it shouldn't
    translate: it's off, no translator is installed, or the languages aren't chosen/are the same.
    An area's own languages win over the ones in the translation settings."""
    if not area_translates or engine() is None:
        return None
    source, target = area_from or settings.from_code, area_to or settings.to_code
    return (source, target) if source and target and source != target else None


# -- downloading ---------------------------------------------------------------------


def download(pair: LanguagePair, on_progress: Callable[[float], None], is_cancelled: Callable[[], bool]) -> None:
    """Slow. Downloads one language file, checked against its pinned checksum, and makes it
    ready to use.
    Raises addon_service.Cancelled, or OSError / ValueError with a readable message.
    Nothing is kept unless all of it arrived."""
    os.makedirs(os.path.join(FOLDER, pair.engine), exist_ok=True)
    staging = pair_folder(pair) + ".installing"
    archive = staging + ".part"
    shutil.rmtree(staging, ignore_errors=True)
    try:
        _fetch(_DATA_URLS[pair.engine] + pair.file, archive, pair, on_progress, is_cancelled)
        (_unpack_argos if pair.engine == ENGINE_ARGOS else _prepare_opus)(archive, staging)
        with open(os.path.join(staging, _READY_FILE), "w", encoding="utf-8") as handle:
            handle.write(pair.md5)
        shutil.rmtree(pair_folder(pair), ignore_errors=True)
        os.replace(staging, pair_folder(pair))
    finally:
        shutil.rmtree(staging, ignore_errors=True)
        if os.path.exists(archive):
            os.remove(archive)
    _forget(pair)
    _forget_usable()


def _fetch(url: str, path: str, pair: LanguagePair, on_progress: Callable[[float], None], is_cancelled) -> None:
    # The download site turns away requests that don't say what program asks.
    request = urllib.request.Request(url, headers={"User-Agent": web.USER_AGENT})
    digest = hashlib.md5(usedforsecurity=False)
    try:
        with web.urlopen(request, timeout=30) as response, open(path, "wb") as handle:
            total = int(response.headers.get("Content-Length") or pair.size or 0)
            done = 0
            while chunk := response.read(_DOWNLOAD_CHUNK):
                if is_cancelled():
                    raise addon_service.Cancelled
                handle.write(chunk)
                digest.update(chunk)
                done += len(chunk)
                if total:
                    on_progress(min(done / total, 1.0))
    except (urllib.error.URLError, TimeoutError) as error:
        raise OSError(f"The download stopped{web.explain(error)}. Check your internet connection and try again.") from error
    if digest.hexdigest() != pair.md5:
        raise ValueError("The downloaded file didn't match its checksum, so it wasn't kept.")


def _unpack_argos(archive_path: str, target: str) -> None:
    """Takes the parts of an Argos language file that translating uses, without the folder they're
    wrapped in. A name that would land outside the target is never extracted."""
    os.makedirs(target)
    root = os.path.realpath(target)
    try:
        with zipfile.ZipFile(archive_path) as archive:
            for info in archive.infolist():
                _, _, name = info.filename.partition("/")
                if info.is_dir() or not (name in _KEPT_FILES or name.startswith(_KEPT_FOLDER)):
                    continue
                destination = os.path.realpath(os.path.join(target, *name.split("/")))
                if not destination.startswith(root + os.sep):
                    raise ValueError("The downloaded file wasn't safe to unpack, so it wasn't kept.")
                os.makedirs(os.path.dirname(destination), exist_ok=True)
                with archive.open(info) as source, open(destination, "wb") as handle:
                    shutil.copyfileobj(source, handle)
    except zipfile.BadZipFile as error:
        raise ValueError("The downloaded file wasn't a language file this app can open, so it wasn't kept.") from error
    if not os.path.exists(os.path.join(target, "model", "model.bin")):
        raise ValueError("The downloaded file had no translation model in it, so it wasn't kept.")


def _prepare_opus(archive_path: str, target: str) -> None:
    """Makes an Opus-MT language file ready to use: the model in it is converted to the
    CTranslate2 form (a second or two), small and quick to run."""
    os.makedirs(target)
    original = target + ".original"
    shutil.rmtree(original, ignore_errors=True)
    os.makedirs(original)
    root = os.path.realpath(original)
    try:
        with zipfile.ZipFile(archive_path) as archive:
            for info in archive.infolist():
                name = info.filename
                if info.is_dir() or "/" in name or not (name in _OPUS_NEEDED or name.endswith(_OPUS_SUFFIXES)):
                    continue
                destination = os.path.realpath(os.path.join(original, name))
                if not destination.startswith(root + os.sep):
                    raise ValueError("The downloaded file wasn't safe to unpack, so it wasn't kept.")
                with archive.open(info) as source, open(destination, "wb") as handle:
                    shutil.copyfileobj(source, handle)
        if not all(os.path.exists(os.path.join(original, name)) for name in _OPUS_NEEDED):
            raise ValueError("The downloaded file wasn't a language file this app can open, so it wasn't kept.")
        _plain_vocabularies_to_yaml(original)
        try:
            from ctranslate2.converters import OpusMTConverter
        except ImportError as error:
            raise ValueError("The translator add-on isn't installed, so the file couldn't be made ready.") from error
        try:
            OpusMTConverter(original).convert(os.path.join(target, "model"), quantization="int8")
        except Exception as error:  # noqa: BLE001 - the converter raises many kinds
            raise ValueError(f"The downloaded file couldn't be made ready: {error}") from error
        for name in ("source.spm", "target.spm"):
            shutil.copyfile(os.path.join(original, name), os.path.join(target, name))
    except zipfile.BadZipFile as error:
        raise ValueError("The downloaded file wasn't a language file this app can open, so it wasn't kept.") from error
    finally:
        shutil.rmtree(original, ignore_errors=True)


def _plain_vocabularies_to_yaml(folder: str) -> None:
    """Some Opus-MT files list their words one to a line (.vocab) where the converter wants
    them as `"word": number` lines (.yml). Those are written, and decoder.yml pointed at them."""
    import yaml

    decoder_path = os.path.join(folder, "decoder.yml")
    with open(decoder_path, encoding="utf-8") as handle:
        decoder = yaml.safe_load(handle)
    vocabs = decoder.get("vocabs", [])
    if not any(name.endswith(".vocab") for name in vocabs):
        return
    converted = []
    for name in vocabs:
        if name.endswith(".vocab"):
            with open(os.path.join(folder, name), encoding="utf-8") as handle:
                words = [line.rstrip("\n\r") for line in handle]
            name += ".yml"
            with open(os.path.join(folder, name), "w", encoding="utf-8") as handle:
                for number, word in enumerate(words):
                    escaped = word.replace("\\", "\\\\").replace('"', '\\"')
                    handle.write(f'"{escaped}": {number}\n')
        converted.append(name)
    decoder["vocabs"] = converted
    with open(decoder_path, "w", encoding="utf-8") as handle:
        yaml.safe_dump(decoder, handle)


def remove(pair: LanguagePair) -> None:
    _forget(pair)
    shutil.rmtree(pair_folder(pair), ignore_errors=True)
    _forget_usable()


def open_folder() -> None:
    folders.open_folder(FOLDER)


# -- translating -------------------------------------------------------------------------

# Language files in memory, the most recently used last: (translator, text splitter).
_loaded: dict[str, tuple] = {}
_loaded_lock = threading.Lock()


def _forget(pair: LanguagePair) -> None:
    with _loaded_lock:
        _loaded.pop(pair.code, None)


def _load(pair: LanguagePair):
    with _loaded_lock:
        if pair.code in _loaded:
            _loaded[pair.code] = _loaded.pop(pair.code)  # Now the most recently used.
            return _loaded[pair.code]
    if not is_downloaded(pair):
        raise TranslationError(f"The language file {pair.from_name} to {pair.to_name} isn't downloaded.")
    try:
        import ctranslate2
        import sentencepiece
    except ImportError as error:
        raise TranslationError("The translator add-on isn't installed.") from error
    folder = pair_folder(pair)
    try:
        translator = _open_translator(ctranslate2, os.path.join(folder, "model"), pair.engine)
        if pair.engine == ENGINE_ARGOS:
            # One SentencePiece model cuts the text up; the answer is put together without it.
            splitter = sentencepiece.SentencePieceProcessor(model_file=os.path.join(folder, "sentencepiece.model"))
            joiner = None
        else:
            splitter = sentencepiece.SentencePieceProcessor(model_file=os.path.join(folder, "source.spm"))
            joiner = sentencepiece.SentencePieceProcessor(model_file=os.path.join(folder, "target.spm"))
    except Exception as error:  # noqa: BLE001 - the libraries raise plain RuntimeError / OSError
        raise TranslationError(f"The language file {pair.from_name} to {pair.to_name} couldn't be opened: {error}") from error
    with _loaded_lock:
        _loaded[pair.code] = (translator, splitter, joiner)
        while len(_loaded) > _LOADED_AT_ONCE:
            del _loaded[next(iter(_loaded))]
    return translator, splitter, joiner


# Set when the graphics card turned out not to work (it opens, then fails at the first translation
# when its drivers are missing): everything runs on the processor until the choice is changed.
_processor_only = False


def _open_translator(ctranslate2, model_folder: str, translator: str):
    """The model on the device and precision chosen; on the processor when that doesn't work
    (a graphics card without its drivers, say)."""
    if _processor_only:
        return ctranslate2.Translator(model_folder, device="cpu")
    chosen = speed(translator)
    try:
        return ctranslate2.Translator(model_folder, device=chosen.device, compute_type=chosen.precision)
    except Exception as error:  # noqa: BLE001 - the library raises plain RuntimeError
        if chosen.device == "cpu" and chosen.precision == "auto":
            raise
        log.warning("Translation couldn't use %s with %s precision (%s), so it uses the processor", chosen.device, chosen.precision, error)
        return ctranslate2.Translator(model_folder, device="cpu")


def reload_models() -> None:
    """Forget the models in memory, so the device and precision chosen are used next time."""
    global _processor_only
    _processor_only = False
    with _loaded_lock:
        _loaded.clear()
        _one_model.clear()


def split_sentences(text: str) -> list[str]:
    """The text cut into sentences and lines, and long sentences into their parts, which is
    how the model is given it."""
    pieces: list[str] = []
    for sentence in (part.strip() for part in _SENTENCE_END.split(text) if part and part.strip()):
        pieces += _clauses(sentence) if len(sentence) >= _LONG_SENTENCE else [sentence]
    return pieces


def split_sentences_plain(text: str) -> list[str]:
    """The text cut into sentences and lines only, for a service that handles long sentences itself."""
    return [part.strip() for part in _SENTENCE_END.split(text) if part and part.strip()]


def _clauses(sentence: str) -> list[str]:
    """A long sentence cut after its commas (and ; and :), never into tiny parts."""
    parts: list[str] = []
    current = ""
    for part in _CLAUSE_END.split(sentence):
        current = f"{current} {part}".strip()
        if len(current) >= _MIN_PART:
            parts.append(current)
            current = ""
    if current:
        if parts:
            parts[-1] = f"{parts[-1]} {current}"
        else:
            parts.append(current)
    return parts


def _translate_pieces(pieces: list[str], pair: LanguagePair) -> list[str]:
    translator, splitter, joiner = _load(pair)
    # A model that writes several languages is told which by a marker word in front of the text.
    start = [pair.marker] if pair.marker else []
    tokens = [start + splitter.encode(piece, out_type=str) for piece in pieces]
    limit = min(256, 4 * max(len(piece) for piece in tokens) + 10)
    try:
        results = translator.translate_batch(
            tokens,
            beam_size=max(1, speed(pair.engine).beam_size),
            num_hypotheses=1,
            length_penalty=0.2,
            # A very short text can send a model round in circles ("OK" came out as a page of
            # "in in in"): the answer is kept to a few times the length of what was asked, and
            # the same three words never repeat.
            max_decoding_length=limit,
            no_repeat_ngram_size=3,
        )
    except RuntimeError as error:
        global _processor_only
        if speed(pair.engine).device == "cpu" or _processor_only:
            raise
        log.warning("Translation failed on the graphics card (%s), so it uses the processor", error)
        with _loaded_lock:
            _loaded.clear()
        _processor_only = True
        return _translate_pieces(pieces, pair)
    answers = []
    for piece, result in zip(pieces, results):
        words = result.hypotheses[0]
        if len(words) >= limit:
            # It ran to the limit: it went round in circles, so what it says is no use. The text is
            # left as it was, which is better than reading nonsense.
            log.warning("Translation of %r didn't end, so the text is left as it is", piece)
            answers.append(piece)
        elif joiner is not None:
            answers.append(joiner.decode(words).strip())
        else:
            # Argos: the model's own words are joined as they are, and a "lower one eighth block" marks where a space goes.
            answers.append("".join(words).replace(_SPACE_MARK, " ").strip())
    return answers


# -- Google Translate -----------------------------------------------------------------------

_GOOGLE_URL = "https://translation.googleapis.com/language/translate/v2"
# Google takes up to 128 pieces and about 5,000 characters at a time.
_GOOGLE_MAX_PIECES = 100
_GOOGLE_MAX_CHARACTERS = 4000


def google_key() -> str | None:
    """The key for Google Translate (and Google voices), or None when none is set up."""
    return online_translators.key(ENGINE_GOOGLE)


def set_google_key(key: str) -> None:
    online_translators.set_key(ENGINE_GOOGLE, key)


def remove_google_key() -> None:
    online_translators.remove_key(ENGINE_GOOGLE)


def test_google_key(key: str) -> str:
    """Slow. Translates a word with the key, to see that it works: what Google answered.
    Raises TranslationError with a readable message."""
    return _google_request(key.strip(), ["Hello"], "en", "fr")[0]


def _google_request(key: str, pieces: list[str], source: str, target: str) -> list[str]:
    body = urllib.parse.urlencode(
        [("q", piece) for piece in pieces]
        + [("source", google_languages.google_code(source)), ("target", google_languages.google_code(target)), ("format", "text")]
    ).encode("utf-8")
    # The key goes in a header, not the address, so it's never in a log line or an error message.
    request = urllib.request.Request(
        _GOOGLE_URL,
        data=body,
        headers={"X-goog-api-key": key, "User-Agent": web.USER_AGENT},
    )
    try:
        with web.urlopen(request, timeout=20) as response:
            answers = json.load(response)["data"]["translations"]
    except urllib.error.HTTPError as error:
        raise TranslationError(_google_error(error)) from error
    except (urllib.error.URLError, TimeoutError) as error:
        raise TranslationError(f"Couldn't reach Google{web.explain(error)}. Check your internet connection.") from error
    except (ValueError, KeyError) as error:
        raise TranslationError("Google's answer wasn't what was expected.") from error
    return [str(answer.get("translatedText", "")) for answer in answers]


def _google_error(error: urllib.error.HTTPError) -> str:
    try:
        message = json.load(error)["error"]["message"]
    except (ValueError, KeyError, TypeError, OSError):
        message = ""
    if error.code == 400 and "key" in message.lower():
        return "Google says the key isn't valid. Check that all of it was copied."
    if error.code == 403:
        return (
            "Google refused the key. Check that the Cloud Translation API is turned on, that billing is "
            f"set up, and that the key is allowed to use it. Google said: {message or 'no reason given'}"
        )
    if error.code == 429:
        return "Google says there were too many requests. Try again in a moment."
    return f"Google Translate: {message or f'error {error.code}'}"


def _google_translate(text: str, source: str, target: str) -> str:
    key = google_key()
    if not key:
        raise TranslationError("Google Translate has no key set up.")
    pieces = [part.strip() for part in _SENTENCE_END.split(text) if part and part.strip()]
    answers: list[str] = []
    batch: list[str] = []
    size = 0
    for piece in pieces:
        if batch and (len(batch) >= _GOOGLE_MAX_PIECES or size + len(piece) > _GOOGLE_MAX_CHARACTERS):
            answers += _google_request(key, batch, source, target)
            batch, size = [], 0
        batch.append(piece)
        size += len(piece)
    if batch:
        answers += _google_request(key, batch, source, target)
    return " ".join(answer.strip() for answer in answers if answer.strip())


# -- NLLB-200 and M2M100: one model for every pair --------------------------------------------

# The model in memory, by translator: (the translator, the SentencePiece model).
_one_model: dict[str, tuple] = {}
# What a language is called inside the model's text, by translator: "eng_Latn" for NLLB, "__en__" for M2M100.
_LANGUAGE_TOKENS = {
    ENGINE_NLLB: lambda code: nllb_languages.nllb_code(code),
    ENGINE_M2M: lambda code: f"__{m2m_languages.m2m_code(code)}__",
}


def _load_one_model(translator_id: str):
    with _loaded_lock:
        if translator_id in _one_model:
            return _one_model[translator_id]
    folder = addon_service.model_folder(ENGINE_ADDONS[translator_id])
    if folder is None:
        raise TranslationError(f"{ENGINE_LABELS[translator_id]} isn't installed.")
    try:
        import ctranslate2
        import sentencepiece
    except ImportError as error:
        raise TranslationError("The translator add-on isn't installed.") from error
    try:
        translator = _open_translator(ctranslate2, folder, translator_id)
        splitter = sentencepiece.SentencePieceProcessor(model_file=os.path.join(folder, "sentencepiece.bpe.model"))
    except Exception as error:  # noqa: BLE001 - the libraries raise plain RuntimeError / OSError
        raise TranslationError(f"{ENGINE_LABELS[translator_id]} couldn't be opened: {error}") from error
    with _loaded_lock:
        _one_model[translator_id] = (translator, splitter)
    return translator, splitter


def _translate_with_one_model(text: str, source: str, target: str, translator_id: str) -> str:
    pieces = split_sentences(text)
    if not pieces:
        return text
    translator, splitter = _load_one_model(translator_id)
    token_of = _LANGUAGE_TOKENS[translator_id]
    source_token, target_token = token_of(source), token_of(target)
    tokens = [[source_token, *splitter.encode(piece, out_type=str), "</s>"] for piece in pieces]
    limit = min(256, 4 * max(len(piece) for piece in tokens) + 10)
    try:
        results = translator.translate_batch(
            tokens,
            target_prefix=[[target_token]] * len(tokens),
            beam_size=max(1, speed(translator_id).beam_size),
            num_hypotheses=1,
            max_decoding_length=limit,
            no_repeat_ngram_size=3,
        )
    except RuntimeError as error:
        global _processor_only
        if speed(translator_id).device == "cpu" or _processor_only:
            raise
        log.warning("Translation failed on the graphics card (%s), so it uses the processor", error)
        with _loaded_lock:
            _one_model.clear()
        _processor_only = True
        return _translate_with_one_model(text, source, target, translator_id)
    answers = []
    for piece, result in zip(pieces, results):
        words = result.hypotheses[0][1:]  # The first is the language it was told to translate into.
        if len(result.hypotheses[0]) >= limit:
            log.warning("Translation of %r didn't end, so the text is left as it is", piece)
            answers.append(piece)
        else:
            answers.append(splitter.decode_pieces(words).strip())
    return " ".join(answer for answer in answers if answer)


def translate(text: str, source: str, target: str, hint: str = "") -> str:
    """The text in the other language. Slow (off the main thread). Raises TranslationError
    with a readable message. hint: what this text is, for the AI translators (an area's own; "" uses the
    one in the translation settings)."""
    translator_id = engine()
    if translator_id == ENGINE_GOOGLE and source != target:
        return _google_translate(text, source, target)
    if translator_id in AI_ENGINES and source != target:
        if route(source, target) is None:
            raise TranslationError(f"There is no translation from {language_name(source)} to {language_name(target)}.")
        return ai_translators.translate(translator_id, text, language_name(source), language_name(target), hint.strip() or settings.hint)
    if translator_id in (ENGINE_DEEPL, ENGINE_MICROSOFT) and source != target:
        pieces = split_sentences_plain(text)
        return " ".join(
            answer.strip() for answer in online_translators.translate(translator_id, pieces, source, target) if answer.strip()
        )
    if translator_id in ONE_MODEL_ENGINES and source != target:
        if route(source, target) is None:
            raise TranslationError(f"There is no translation from {language_name(source)} to {language_name(target)}.")
        return _translate_with_one_model(text, source, target, translator_id)
    steps = route(source, target)
    if steps is None:
        raise TranslationError(f"There is no translation from {language_name(source)} to {language_name(target)}.")
    pieces = split_sentences(text)
    if not steps or not pieces:
        return text
    for pair in steps:
        pieces = _translate_pieces(pieces, pair)
    return " ".join(piece.strip() for piece in pieces if piece.strip())

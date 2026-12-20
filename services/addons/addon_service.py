"""Add-ons: optional engines downloaded into this app's own data folder, one
subfolder each. No Qt/UI code here: callers list the known add-ons, ask for
their versions (slow: off the main thread), then install or remove one by id
and read back what's installed.

An add-on is either a program from a GitHub release, or a set of Python
libraries (pinned, exact versions) from PyPI. The libraries are unpacked into
the add-on's own folder and made importable by activate_installed(), so the
app can use them without them being part of the app itself.

Nothing is written outside ADDONS_DIR, and removing an add-on is deleting
its subfolder. Where each add-on comes from is the SOURCES list below, so
the app only ever downloads from places named in this file.
"""
import logging
import importlib
import json
import os
import re
import shutil
import sys
import tarfile
import threading
import urllib.error
import urllib.request
import zipfile
from collections.abc import Callable
from dataclasses import dataclass, replace

from constants import ADDONS_DIR, ICONS_DIR, ONLINE_SERVICES_DIR
from services.layouts import download_counter
from services.system import folders, web


VOICE_ENGINE = "voice_engine"
OCR_ENGINE = "ocr_engine"
TRANSLATOR = "translator"
# A part that other add-ons share (the translators' engine): no tile of its own, shown inside their panels.
ENGINE = "engine"
# The order they are shown in on the Add-ons tab.
KIND_LABELS = {OCR_ENGINE: "OCR Engines", VOICE_ENGINE: "Voice Engines", TRANSLATOR: "Translators"}

_FILES_FOLDER = "files"
_RECORD_FILE = "addon.json"
# Where an add-on's own big data files (like a voice model) go, next to its libraries.
_MODEL_FOLDER = "model"
# Python libraries come from PyPI, and only from files hosted there.
_PYPI_FILES_HOST = "https://files.pythonhosted.org/"
_DOWNLOAD_CHUNK = 64 * 1024
_API_TIMEOUT = 15


@dataclass(frozen=True)
class AddonFile:
    """A plain file the add-on downloads, kept as `name` (a path inside its model
    folder), which is where `source` is on the add-on's data_url."""

    name: str
    size: int
    sha256: str
    source: str = ""


@dataclass(frozen=True)
class AddonVariant:
    """One way to have an add-on: the files it takes (like a model in one quality)."""

    name: str
    files: tuple[AddonFile, ...]
    # A few words on how good it is, shown next to the name.
    note: str = ""

    def size(self) -> int:
        return sum(file.size for file in self.files)


@dataclass(frozen=True)
class AddonSource:
    id: str
    name: str
    description: str
    kind: str
    # The GitHub repository the add-on comes from ("owner/name"), where its page is.
    repo: str
    # For an add-on made of Python libraries: each as "name==version", the first
    # being the add-on itself. All of them are installed, at these versions
    # unless the user updates to newer ones.
    python_packages: tuple[str, ...] = ()
    # About how much downloading python_packages takes, in bytes (shown before).
    approx_size: int = 0
    # For an add-on with big data files: the address they're all under (an AddonFile's
    # `source` goes after it), and the ways to have it. The first is the one chosen to
    # begin with; one is installed.
    data_url: str = ""
    variants: tuple[AddonVariant, ...] = ()
    # An extra line of help under its name, for something people need to know about it.
    note: str = ""
    # Its own page, when that isn't the GitHub page of `repo` (where its files come from).
    page: str = ""
    # The add-on (by id) whose libraries this one runs on, shared with the other add-ons that use it. It is installed
    # first when it isn't there, and this add-on only adds its own files.
    needs_engine: str = ""

    def version(self) -> str | None:
        """What a python_packages add-on is at: the version of its first package."""
        return self.python_packages[0].partition("==")[2] if self.python_packages else None


@dataclass(frozen=True)
class Release:
    version: str
    published: str
    url: str
    size: int
    # Lowercase hex SHA-256, when there is one for the file.
    sha256: str | None
    # For a variant: how good it is (see AddonVariant).
    note: str = ""


def version_numbers(version: str) -> tuple[int, ...]:
    """"v1.8.0" as (1, 8, 0), so versions can be compared by size."""
    return tuple(int(part) for part in re.findall(r"\d+", version))


def latest_version(addon: AddonSource) -> str:
    """The newest version of the add-on's main library that PyPI has. Slow. Raises
    OSError with a readable message when PyPI can't be reached."""
    name = addon.python_packages[0].partition("==")[0]
    request = urllib.request.Request(
        f"https://pypi.org/pypi/{name}/json", headers={"User-Agent": web.USER_AGENT}
    )
    try:
        with web.urlopen(request, timeout=_API_TIMEOUT) as response:
            return str(json.load(response)["info"]["version"])
    except (urllib.error.URLError, TimeoutError, ValueError, KeyError) as error:
        raise OSError(f"Couldn't reach the Python package list{web.explain(error)}. Check your internet connection and try again.") from error


PREVIOUS_VERSION_COUNT = 5
# The version an add-on with nothing of its own to download is "at" once installed. Only kept in its saved note, never shown.
TURNED_ON = "Turned on"

_PLAIN_VERSION = re.compile(r"\d+(\.\d+)*")


def other_versions(addon: AddonSource, count: int = PREVIOUS_VERSION_COUNT) -> tuple[list[str], list[str]]:
    """(newer, older): the versions of the add-on's main library that PyPI has besides the one this app ships,
    each newest first, that have a download for a Python like this one's (no test releases). At most `count` older
    ones. Slow. Raises OSError with a readable message when PyPI can't be reached."""
    shipped = addon.version()
    if not addon.python_packages or not shipped:
        return [], []
    name = addon.python_packages[0].partition("==")[0]
    request = urllib.request.Request(
        f"https://pypi.org/pypi/{name}/json", headers={"User-Agent": web.USER_AGENT}
    )
    try:
        with web.urlopen(request, timeout=_API_TIMEOUT) as response:
            published = json.load(response)["releases"]
    except (urllib.error.URLError, TimeoutError, ValueError, KeyError) as error:
        raise OSError(f"Couldn't reach the Python package list{web.explain(error)}. Check your internet connection and try again.") from error
    newer, older = [], []
    for version, files in published.items():
        if not _PLAIN_VERSION.fullmatch(version) or version_numbers(version) == version_numbers(shipped):
            continue
        if any(entry.get("packagetype") == "bdist_wheel" and not entry.get("yanked") for entry in files):
            (newer if version_numbers(version) > version_numbers(shipped) else older).append(version)
    newer.sort(key=version_numbers, reverse=True)
    older.sort(key=version_numbers, reverse=True)
    return newer, older[:count]


def _part_name(pin: str) -> str:
    return pin.partition("==")[0]


def newest_parts(addon: AddonSource) -> tuple[str, ...]:
    """Each library the add-on is made of as "name==version", at the newest version PyPI has a download of for this
    computer (no test releases). Slow. Raises OSError with a readable message when PyPI can't be reached."""
    from concurrent.futures import ThreadPoolExecutor

    from packaging import tags, utils

    usable = set(tags.sys_tags())

    def fits(files: list) -> bool:
        for entry in files:
            if entry.get("packagetype") != "bdist_wheel" or entry.get("yanked"):
                continue
            try:
                if usable & utils.parse_wheel_filename(entry["filename"])[3]:
                    return True
            except (KeyError, ValueError):
                logging.getLogger(__name__).debug("Unreadable file name", exc_info=True)
        return False

    def newest(pin: str) -> str:
        name, _, shipped = pin.partition("==")
        request = urllib.request.Request(f"https://pypi.org/pypi/{name}/json", headers={"User-Agent": web.USER_AGENT})
        try:
            with web.urlopen(request, timeout=_API_TIMEOUT) as response:
                published = json.load(response)["releases"]
        except (urllib.error.URLError, TimeoutError, ValueError, KeyError) as error:
            raise OSError(f"Couldn't reach the Python package list{web.explain(error)}. Check your internet connection and try again.") from error
        versions = sorted((v for v in published if _PLAIN_VERSION.fullmatch(v)), key=version_numbers, reverse=True)
        found = next((v for v in versions if fits(published[v])), shipped)
        return f"{name}=={found}"

    with ThreadPoolExecutor(max_workers=8) as pool:
        return tuple(pool.map(newest, addon.python_packages))


def installed_parts(addon_id: str) -> tuple[str, ...]:
    """The libraries an installed add-on has, each as "name==version"."""
    if installed_version(addon_id) is None:
        return ()
    return tuple((_record(addon_id) or {}).get("packages", ()))


def has_newer_parts(addon_id: str, newest: tuple[str, ...]) -> bool:
    """Whether any library in `newest` is newer than the one the installed add-on has."""
    have = {_part_name(pin): pin.partition("==")[2] for pin in installed_parts(addon_id)}
    return any(
        _part_name(pin) in have and version_numbers(pin.partition("==")[2]) > version_numbers(have[_part_name(pin)])
        for pin in newest
    )


def newer_part_changes(addon_id: str, newest: tuple[str, ...]) -> list[tuple[str, str, str]]:
    """The libraries (besides the add-on itself) of the installed add-on that have a newer version, as (name, installed, newer)."""
    have = {_part_name(pin): pin.partition("==")[2] for pin in installed_parts(addon_id)}
    main = _part_name(installed_parts(addon_id)[0]) if installed_parts(addon_id) else ""
    return [
        (_part_name(pin), have[_part_name(pin)], pin.partition("==")[2])
        for pin in newest
        if _part_name(pin) in have and _part_name(pin) != main
        and version_numbers(pin.partition("==")[2]) > version_numbers(have[_part_name(pin)])
    ]


def newer_part_count(addon_id: str, newest: tuple[str, ...]) -> int:
    """How many libraries besides the main one have a newer version than the installed add-on has."""
    have = installed_parts(addon_id)
    helpers = {_part_name(pin) for pin in have[1:]}
    return sum(has_newer_parts(addon_id, (pin,)) for pin in newest if _part_name(pin) in helpers)


def page_url(addon: AddonSource) -> str:
    """The add-on's page, to read more about it: its own, or its GitHub page."""
    return addon.page or f"https://github.com/{addon.repo}"




class Cancelled(Exception):
    """The user cancelled a download."""


SOURCES: list[AddonSource] = [
    AddonSource(
        id="kokoro",
        name="Kokoro",
        description="Very natural AI voices that work offline.",
        note="You download its voices in the Voice Manager tab. There are 49: 28 in English, 8 in Chinese (simpler pronunciation, so they sound less natural), and a few in Spanish, French, Hindi, Italian and Portuguese.",
        kind=VOICE_ENGINE,
        # Kokoro is made by hexgrad, and its page is the one people want to read. hexgrad
        # publishes the model for PyTorch only; the ONNX files this app runs are the ones
        # onnx-community publishes on Hugging Face, made from hexgrad's model.
        repo="",
        page="https://huggingface.co/hexgrad/Kokoro-82M",
        # onnxruntime and numpy, the others it needs, are part of the app.
        python_packages=(
            "kokoro-onnx==0.6.1",
            "espeakng-loader==0.2.4",
            "phonemizer==3.4.0",
            "attrs==26.1.0",
            "cloudpickle==3.1.2",
            "dlinfo==2.0.0",
            "joblib==1.6.0",
            "typing_extensions==4.16.0",
        ),
        approx_size=10_000_000,
        data_url="https://huggingface.co/onnx-community/Kokoro-82M-v1.0-ONNX/resolve/main/",
        # The model's own names. The first is the best quality, and the one chosen to begin with.
        variants=(
            AddonVariant(
                "Kokoro v1.0 fp32",
                (
                    AddonFile("model.onnx", 325_532_232, "8fbea51ea711f2af382e88c833d9e288c6dc82ce5e98421ea61c058ce21a34cb", "onnx/model.onnx"),
                ),
                note="Quality: Best",
            ),
            AddonVariant(
                "Kokoro v1.0 fp16",
                (
                    AddonFile("model.onnx", 163_234_740, "ba4527a874b42b21e35f468c10d326fdff3c7fc8cac1f85e9eb6c0dfc35c334a", "onnx/model_fp16.onnx"),
                ),
                note="Quality: Good",
            ),
            AddonVariant(
                "Kokoro v1.0 int8",
                (
                    AddonFile("model.onnx", 92_361_116, "fbae9257e1e05ffc727e951ef9b9c98418e6d79f1c9b6b13bd59f5c9028a1478", "onnx/model_quantized.onnx"),
                ),
                note="Quality: Basic",
            ),
        ),
    ),
    AddonSource(
        id="rapidocr",
        name="RapidOCR",
        description="An OCR engine that reads text from the screen well, in many languages.",
        kind=OCR_ENGINE,
        repo="RapidAI/RapidOCR",
        # Its libraries, exactly as tested together. Ones the app already has
        # (numpy, Pillow, onnxruntime, PyYAML) aren't repeated here.
        python_packages=(
            "rapidocr==3.10.0",
            "opencv-python-headless==5.0.0.93",
            "pyclipper==1.4.0",
            "Shapely==2.2.0",
            "omegaconf==2.4.0",
            "colorlog==6.12.0",
            "six==1.17.0",
            "tqdm==4.70.1",
            "colorama==0.4.6",
            "requests==2.34.2",
            "certifi==2026.10.23",
            "charset-normalizer==3.5.2",
            "idna==3.20",
            "urllib3==2.8.0",
        ),
        approx_size=74_000_000,
    ),
    AddonSource(
        id="piper",
        name="Piper TTS",
        description="Natural TTS voices that work offline.",
        note="You download its voices in the Voice Manager tab. There are about 150, in over 50 languages.",
        kind=VOICE_ENGINE,
        repo="OHF-Voice/piper1-gpl",
        # onnxruntime and numpy, the others it needs, are part of the app.
        python_packages=("piper-tts==1.8.0", "pathvalidate==3.3.1"),
        approx_size=34_300_000,
    ),
    AddonSource(
        id="ctranslate2",
        name="Translation Engine",
        description=(
            "The part that does the translating. Argos Translate, Opus-MT, M2M100 and NLLB-200 are different sets of "
            "language data for it, so they all use this one engine. Update it once and they all get the update."
        ),
        note="A language pair can translate better in one of them than in another, so try a different translator if a translation reads badly.",
        kind=ENGINE,
        repo="OpenNMT/CTranslate2",
        # CTranslate2 runs the language data, and sentencepiece splits the text into the pieces it works with.
        # numpy and PyYAML, the others it needs, are part of the app.
        python_packages=("ctranslate2==4.8.4", "sentencepiece==0.2.2"),
        approx_size=21_000_000,
    ),
    AddonSource(
        id="argos",
        name="Argos Translate",
        description="Many language pairs, one download for each (65 to 285 MB). Quick, and good for the common languages.",
        note="You download its languages in its settings above.",
        kind=TRANSLATOR,
        repo="argosopentech/argos-translate",
        needs_engine="ctranslate2",
    ),
    AddonSource(
        id="opusmt",
        name="Opus-MT",
        description=(
            "Many language pairs, one download for each (100 to 900 MB), mostly to or from English. Each is made "
            "ready once after downloading."
        ),
        note="You download its languages in its settings above.",
        kind=TRANSLATOR,
        repo="Helsinki-NLP/Opus-MT",
        needs_engine="ctranslate2",
    ),
    AddonSource(
        id="nllb",
        name="NLLB-200",
        description="One download for about 200 languages, including rare ones. Free for non-commercial use only.",
        note="Its model is by Meta (CC BY-NC 4.0).",
        kind=TRANSLATOR,
        repo="",
        page="https://huggingface.co/facebook/nllb-200-distilled-1.3B",
        needs_engine="ctranslate2",
        # Each file is named by where it is on Hugging Face. The models were made ready for CTranslate2
        # (a smaller size, 8-bit) by OpenNMT, who make CTranslate2, and by JustFrederik; the tokenizer
        # file is Meta's own.
        data_url="https://huggingface.co/",
        variants=(
            AddonVariant(
                "NLLB-200 1.3B",
                (
                    AddonFile("model.bin", 1377755738, "89dc4b9eb7f4dcd3ff36023c9b1c55fcecb47ddc0df97ab31b068ef9cf194940", "OpenNMT/nllb-200-distilled-1.3B-ct2-int8/resolve/main/model.bin"),
                    AddonFile("config.json", 1071, "bb11352c2579e31d4251500cd3d813beb6ab083c8a60268db52e9698c1c9cda2", "OpenNMT/nllb-200-distilled-1.3B-ct2-int8/resolve/main/config.json"),
                    AddonFile("shared_vocabulary.json", 5921176, "af53bfd0e6f726209e7325e45b87ab3b14e5856f7d42d7b9be91de3287c45267", "OpenNMT/nllb-200-distilled-1.3B-ct2-int8/resolve/main/shared_vocabulary.json"),
                    AddonFile("sentencepiece.bpe.model", 4852054, "14bb8dfb35c0ffdea7bc01e56cea38b9e3d5efcdcb9c251d6b40538e1aab555a", "facebook/nllb-200-distilled-1.3B/resolve/main/sentencepiece.bpe.model"),
                ),
                note="Quality: Better",
            ),
            AddonVariant(
                "NLLB-200 600M",
                (
                    AddonFile("model.bin", 622595991, "ed1beaf75134de7505315a5223162f56acff397eff6b50638a500d3936fe707b", "JustFrederik/nllb-200-distilled-600M-ct2-int8/resolve/main/model.bin"),
                    AddonFile("config.json", 159, "0c2f6fa2057c7264d052fb4a62ba3476eeae70487acddfa8e779a53a00cbf44c", "JustFrederik/nllb-200-distilled-600M-ct2-int8/resolve/main/config.json"),
                    AddonFile("shared_vocabulary.txt", 2568098, "a132a83330f45514c2476eb81d1d69b3c41762264d16ce0a7ea982e5d6c728e5", "JustFrederik/nllb-200-distilled-600M-ct2-int8/resolve/main/shared_vocabulary.txt"),
                    AddonFile("sentencepiece.bpe.model", 4852054, "14bb8dfb35c0ffdea7bc01e56cea38b9e3d5efcdcb9c251d6b40538e1aab555a", "facebook/nllb-200-distilled-1.3B/resolve/main/sentencepiece.bpe.model"),
                ),
                note="Quality: Good, smaller",
            ),
        ),
    ),
    AddonSource(
        id="m2m100",
        name="M2M100",
        description="One download for 100 languages, any language to any other. Good for a pair the others don't have.",
        note="Its model is by Meta, and free to use (MIT).",
        kind=TRANSLATOR,
        repo="",
        page="https://huggingface.co/facebook/m2m100_418M",
        needs_engine="ctranslate2",
        # Made ready for CTranslate2 (a smaller size, 8-bit) by jncraton.
        data_url="https://huggingface.co/",
        variants=(
            AddonVariant(
                "M2M100 1.2B",
                (
                    AddonFile("model.bin", 1249655149, "c97df052a558895317312470e1ff7cb8eae5416f7ae16214a2983c6853dd3ce5", "jncraton/m2m100_1.2B-ct2-int8/resolve/main/model.bin"),
                    AddonFile("config.json", 189, "4244772990e30069563e3ddfb4ad6dc95bdfd2ac3de667ea8858c9b0a8433fa8", "jncraton/m2m100_1.2B-ct2-int8/resolve/main/config.json"),
                    AddonFile("shared_vocabulary.json", 2796509, "7eb5d0ff184c6095c7c10f9911c0aea492250abd12854f9c3d787c64b1c6397e", "jncraton/m2m100_1.2B-ct2-int8/resolve/main/shared_vocabulary.json"),
                    AddonFile("sentencepiece.bpe.model", 2423393, "d8f7c76ed2a5e0822be39f0a4f95a55eb19c78f4593ce609e2edbc2aea4d380a", "jncraton/m2m100_1.2B-ct2-int8/resolve/main/sentencepiece.bpe.model"),
                ),
                note="Quality: Better",
            ),
            AddonVariant(
                "M2M100 418M",
                (
                    AddonFile("model.bin", 490667713, "d6703dd9f920ff896e45c3d97b490761bed5944937b90bbe6a7245f5652542d4", "jncraton/m2m100_418M-ct2-int8/resolve/main/model.bin"),
                    AddonFile("config.json", 189, "4244772990e30069563e3ddfb4ad6dc95bdfd2ac3de667ea8858c9b0a8433fa8", "jncraton/m2m100_418M-ct2-int8/resolve/main/config.json"),
                    AddonFile("shared_vocabulary.json", 2796509, "7eb5d0ff184c6095c7c10f9911c0aea492250abd12854f9c3d787c64b1c6397e", "jncraton/m2m100_418M-ct2-int8/resolve/main/shared_vocabulary.json"),
                    AddonFile("sentencepiece.bpe.model", 2423393, "d8f7c76ed2a5e0822be39f0a4f95a55eb19c78f4593ce609e2edbc2aea4d380a", "jncraton/m2m100_418M-ct2-int8/resolve/main/sentencepiece.bpe.model"),
                ),
                note="Quality: Good, smaller",
            ),
        ),
    ),
]


def sources() -> list[AddonSource]:
    """The add-ons that exist for this computer's system."""
    return [
        source
        for source in SOURCES
        if source.python_packages or source.variants or source.needs_engine or source.asset_name() is not None
    ]


def source(addon_id: str) -> AddonSource:
    for candidate in SOURCES:
        if candidate.id == addon_id:
            return candidate
    raise ValueError(f"Unknown add-on: {addon_id}")


# -- what's installed ---------------------------------------------------------------


def folder(addon_id: str) -> str:
    """The add-on's own folder (it may not exist)."""
    return os.path.join(ADDONS_DIR, addon_id)


def model_folder(addon_id: str) -> str | None:
    """Where an installed add-on's data files (its model) are, or None if it isn't installed."""
    path = os.path.join(folder(addon_id), _MODEL_FOLDER)
    return path if installed_version(addon_id) is not None and os.path.isdir(path) else None


def files_folder(addon_id: str) -> str | None:
    """Where an installed add-on's files are, or None if it isn't installed."""
    path = os.path.join(folder(addon_id), _FILES_FOLDER)
    return path if installed_version(addon_id) is not None and os.path.isdir(path) else None


def has_problem(addon_id: str) -> bool:
    """Whether an installed add-on is missing files it needs (deleted by hand, or left half done by
    a failed update). False for one that isn't installed."""
    if installed_version(addon_id) is None:
        return False
    addon = source(addon_id)
    if addon.needs_engine and has_problem(addon.needs_engine):
        return True  # What it runs on is damaged.

    def has_files(path: str) -> bool:
        try:
            return any(True for _ in os.scandir(path))
        except OSError:
            logging.getLogger(__name__).debug("Ignored an error (addon_service.py line 376)", exc_info=True)
            return False

    if addon.needs_engine and not addon.variants:
        return False  # Nothing of its own but the note that it is installed.
    if (addon.python_packages or not addon.variants) and not has_files(os.path.join(folder(addon_id), _FILES_FOLDER)):
        return True
    return bool(addon.variants) and not has_files(os.path.join(folder(addon_id), _MODEL_FOLDER))


# The add-ons' records as last read, by file: (when the file changed, its size, the record). Asked for many times
# while the pages are made, so a file is read again only when it changed.
_record_cache: dict[str, tuple[int, int, dict | None]] = {}


def _record(addon_id: str) -> dict | None:
    path = os.path.join(folder(addon_id), _RECORD_FILE)
    try:
        stamp = os.stat(path)
        cached = _record_cache.get(path)
        if cached is not None and cached[:2] == (stamp.st_mtime_ns, stamp.st_size):
            return dict(cached[2]) if cached[2] is not None else None
        with open(path, encoding="utf-8") as handle:
            record = json.load(handle)
    except (OSError, ValueError):
        logging.getLogger(__name__).debug("Ignored an error (addon_service.py line 388)", exc_info=True)
        _record_cache.pop(path, None)
        return None
    record = record if isinstance(record, dict) else None
    _record_cache[path] = (stamp.st_mtime_ns, stamp.st_size, record)
    return dict(record) if record is not None else None


def installed_version(addon_id: str) -> str | None:
    record = _record(addon_id)
    if record is None or record.get("removing"):
        return None
    addon = next((candidate for candidate in SOURCES if candidate.id == addon_id), None)
    if addon is not None and addon.needs_engine and ("packages" in record or installed_version(addon.needs_engine) is None):
        return None  # Made when it had libraries of its own, or its engine is gone: it can't run.
    if addon is not None and addon.python_packages and "packages" not in record:
        return None  # Left by an older kind of add-on of the same name (a program, not libraries).
    if addon is not None and addon.variants and record.get("data_url") != addon.data_url:
        return None  # Its files came from somewhere else than they do now.
    version = record.get("version")
    return version if isinstance(version, str) else None


def activate_installed() -> None:
    """Makes the Python libraries of every installed add-on importable. Call this
    when the app starts, before anything imports them, and after installing one.
    They go first, so the exact versions an add-on was tested with are the ones used,
    even when another copy of a library (an older one, say) is installed on the computer."""
    for addon in SOURCES:
        path = files_folder(addon.id) if addon.python_packages else None
        if path is not None:
            if path in sys.path:
                sys.path.remove(path)
            sys.path.insert(0, path)
    importlib.invalidate_caches()


def finish_pending_removals() -> None:
    """Deletes the add-ons that were uninstalled while their files were still in use.
    Call this when the app starts, before anything has loaded them."""
    for addon in SOURCES:
        # One made when it still had libraries of its own: they are the engine's now, so the old folder goes.
        old_record = _record(addon.id) if addon.needs_engine else None
        if old_record is not None and "packages" in old_record:
            shutil.rmtree(folder(addon.id), ignore_errors=True)
        # Old copies and half-made new ones that an update could not delete while their files were in use.
        for suffix in (".old", ".installing"):
            leftover = folder(addon.id) + suffix
            if os.path.isdir(leftover):
                shutil.rmtree(leftover, ignore_errors=True)
        record = _record(addon.id)
        if record is not None and record.get("removing"):
            # The note about it stays until everything else is gone, so a file still
            # in use now is tried again next time.
            shutil.rmtree(os.path.join(folder(addon.id), _FILES_FOLDER), ignore_errors=True)
            if not os.path.exists(os.path.join(folder(addon.id), _FILES_FOLDER)):
                shutil.rmtree(folder(addon.id), ignore_errors=True)


def folders_waiting_to_be_deleted() -> list[str]:
    """The folders that could not be deleted while the app ran (an old copy left by an update, an uninstalled
    add-on whose libraries were loaded) and are still there."""
    waiting = []
    for addon in SOURCES:
        for suffix in (".old", ".installing"):
            if os.path.isdir(folder(addon.id) + suffix):
                waiting.append(folder(addon.id) + suffix)
        record = _record(addon.id)
        if record is not None and record.get("removing"):
            waiting.append(folder(addon.id))
    return waiting


# How long the cleanup started at exit waits, so Windows has let go of the files by then.
_CLEANUP_DELAY_SECONDS = 5


def delete_waiting_folders_after_exit() -> None:
    """Call as the app closes. Windows can't delete the libraries a running app has loaded, so what is left waits
    for the next start; this makes sure it doesn't wait forever: a small hidden helper deletes those folders a few
    seconds after the app has ended, even if the app is never opened again. Windows only (elsewhere a file in
    use can be deleted)."""
    waiting = folders_waiting_to_be_deleted()
    if not waiting or sys.platform != "win32":
        return
    import subprocess

    inside = os.path.normcase(os.path.abspath(ADDONS_DIR)) + os.sep
    # Only ever folders in the add-ons folder, whatever was asked for.
    waiting = [path for path in waiting if os.path.normcase(os.path.abspath(path)).startswith(inside)]
    # A small script file, so paths with spaces in them need no quoting tricks on the command line.
    lines = ["@echo off", f"ping -n {_CLEANUP_DELAY_SECONDS + 1} 127.0.0.1 >nul"]
    lines += [f'rmdir /s /q "{path}"' for path in waiting]
    lines.append('del "%~f0"')
    try:
        import tempfile

        handle, script = tempfile.mkstemp(suffix=".cmd", prefix="gtr_cleanup_")
        with os.fdopen(handle, "w", encoding="mbcs") as file:
            file.write("\r\n".join(lines) + "\r\n")
        subprocess.Popen(
            ["cmd.exe", "/c", script],
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            creationflags=0x08000000 | 0x00000008,  # No window, and not tied to this program ending.
            close_fds=True,
        )
        logging.info("Cleanup of %d leftover folder(s) will run after the app has closed", len(waiting))
    except OSError:
        logging.getLogger(__name__).debug("Couldn't start the cleanup", exc_info=True)


# -- asking GitHub --------------------------------------------------------------------


def releases(addon: AddonSource, previous: list[str] | None = None, newer: list[str] | None = None) -> list[Release]:
    """What an add-on can be installed as: its variants (the models to choose from), or the version it
    ships with and the ones in `newer` and `previous` (see other_versions), when they were looked up, newest
    first."""
    if addon.variants:
        # Pinned in this app too: the choices are the variants.
        return [
            Release(
                version=variant.name,
                published="",
                url="",
                size=addon.approx_size + variant.size(),
                sha256=None,
                note=variant.note,
            )
            for variant in addon.variants
        ]
    if addon.needs_engine and not addon.variants:
        # Nothing of its own to download: installing it is the only choice.
        return [Release(version=TURNED_ON, published="", url="", size=0, sha256=None)]
    if addon.python_packages:
        # Pinned in this app, so there's nothing to look up: one version, the one it ships with.
        return [
            Release(
                version=version,
                published="",
                url="",
                size=addon.approx_size,
                sha256=None,
            )
            # Newest first, whichever of them the app ships.
            for version in sorted(
                {addon.version() or "", *(newer or []), *(previous or [])}, key=version_numbers, reverse=True
            )
        ]
    return []


# -- installing and removing ------------------------------------------------------------


def install(
    addon: AddonSource,
    release: Release,
    on_progress: Callable[[float], None],
    is_cancelled: Callable[[], bool],
    parts: tuple[str, ...] = (),
) -> None:
    """parts: library versions ("name==version") to install in place of the ones the app ships.
    Slow. on_progress gets 0.0-1.0 while downloading. Replaces any version
    already installed. Raises Cancelled, or OSError / ValueError with a
    readable message. Whatever was installed before is only touched once the
    new download has been checked and unpacked."""
    shipped = addon.version()
    if parts:
        wanted = {_part_name(pin): pin for pin in parts}
        addon = replace(addon, python_packages=tuple(wanted.get(_part_name(pin), pin) for pin in addon.python_packages))
    if addon.python_packages and (parts or release.version != shipped) and _PLAIN_VERSION.fullmatch(release.version):
        # The version picked of the main library, older or newer.
        name = addon.python_packages[0].partition("==")[0]
        addon = replace(addon, python_packages=(f"{name}=={release.version}", *addon.python_packages[1:]))
    logging.info("Add-on %s: installing %s (about %s bytes)", addon.id, release.version, release.size or addon.approx_size)
    if addon.needs_engine and installed_version(addon.needs_engine) is None:
        # The engine it runs on comes first, once; every add-on that uses it shares it.
        engine = source(addon.needs_engine)
        own_bytes = next((variant.size() for variant in addon.variants if variant.name == release.version), 0)
        share = engine.approx_size / (engine.approx_size + own_bytes) if own_bytes else 1.0
        install(engine, releases(engine)[0], lambda fraction: on_progress(fraction * share), is_cancelled)
        on_progress = _after(on_progress, share)
    os.makedirs(ADDONS_DIR, exist_ok=True)
    staging = folder(addon.id) + ".installing"
    shutil.rmtree(staging, ignore_errors=True)
    os.makedirs(staging)
    try:
        _install_downloads(addon, release, staging, on_progress, is_cancelled)
        with open(os.path.join(staging, _RECORD_FILE), "w", encoding="utf-8") as handle:
            record = {"version": release.version, "published": release.published}
            if addon.python_packages:
                record["packages"] = list(addon.python_packages)
            if addon.needs_engine:
                record["engine"] = addon.needs_engine
            if addon.variants:
                record["data_url"] = addon.data_url
            json.dump(record, handle)
        _swap_in(staging, folder(addon.id))
    except Cancelled:
        logging.info("Add-on %s: install cancelled", addon.id)
        raise
    except (OSError, ValueError) as error:
        logging.warning("Add-on %s: install failed: %s", addon.id, error)
        raise
    finally:
        shutil.rmtree(staging, ignore_errors=True)
    logging.info("Add-on %s: installed %s", addon.id, release.version)
    # Counted (once per computer) in the background, so the install never waits on it.
    threading.Thread(target=download_counter.report_addon_installed, args=(addon.id, addon.name), daemon=True).start()
    activate_installed()


def _after(on_progress: Callable[[float], None], done: float) -> Callable[[float], None]:
    """Progress for what comes after a part that was `done` of the whole: it starts there and ends at 1."""
    return lambda fraction: on_progress(done + fraction * (1.0 - done))


def _install_downloads(
    addon: AddonSource,
    release: Release,
    staging: str,
    on_progress: Callable[[float], None],
    is_cancelled: Callable[[], bool],
) -> None:
    """Downloads everything the add-on is made of, each file checked against its
    checksum (PyPI's for a library, the one pinned in SOURCES for a data file): its
    libraries are unpacked into the files folder, and the data files of the variant
    `release` names are put in the model folder. Progress covers all of it."""
    wheels = [_find_wheel(pin) for pin in addon.python_packages]
    data_files: list[tuple[Release, str]] = []
    if addon.variants:
        variant = next((candidate for candidate in addon.variants if candidate.name == release.version), addon.variants[0])
        for file in variant.files:
            # Only from the address this add-on names, never from one given elsewhere.
            url = addon.data_url + (file.source or file.name)
            data_files.append((Release(version="", published="", url=url, size=file.size, sha256=file.sha256), file.name))
    total = sum(wheel.size for wheel in wheels) + sum(item.size for item, _ in data_files) or 1
    done = 0

    def progress_for(size: int, before: int) -> Callable[[float], None]:
        return lambda fraction: on_progress(min((before + fraction * size) / total, 1.0))

    target = os.path.join(staging, _FILES_FOLDER)
    for number, wheel in enumerate(wheels):
        path = os.path.join(staging, f"{number}.whl.part")
        _download(wheel, path, progress_for(wheel.size, done), is_cancelled)
        _unpack(path, target)
        os.remove(path)
        done += wheel.size
    if data_files:
        model_dir = os.path.join(staging, _MODEL_FOLDER)
        os.makedirs(model_dir)
        for item, name in data_files:
            final = os.path.join(model_dir, *name.split("/"))
            os.makedirs(os.path.dirname(final), exist_ok=True)
            _download(item, final + ".part", progress_for(item.size, done), is_cancelled)
            os.replace(final + ".part", final)
            done += item.size


def _find_wheel(pin: str) -> Release:
    """The file to download for "name==version" that fits this computer's Python and
    system. Slow. Raises OSError with a readable message."""
    from packaging import tags, utils

    name, _, version = pin.partition("==")
    request = urllib.request.Request(
        f"https://pypi.org/pypi/{name}/{version}/json", headers={"User-Agent": web.USER_AGENT}
    )
    try:
        with web.urlopen(request, timeout=_API_TIMEOUT) as response:
            data = json.load(response)
    except (urllib.error.URLError, TimeoutError, ValueError) as error:
        raise OSError(f"Couldn't reach the Python package list{web.explain(error)}. Check your internet connection and try again.") from error

    # The file whose tags this Python likes best (the earliest in its own list).
    ranking = {tag: rank for rank, tag in enumerate(tags.sys_tags())}
    best = None
    for entry in data.get("urls", []):
        if entry.get("packagetype") != "bdist_wheel" or entry.get("yanked"):
            continue
        try:
            wheel_tags = utils.parse_wheel_filename(entry["filename"])[3]
        except (KeyError, ValueError):
            logging.getLogger(__name__).debug("Ignored an error (addon_service.py line 556)", exc_info=True)
            continue
        rank = min((ranking[tag] for tag in wheel_tags if tag in ranking), default=None)
        if rank is not None and (best is None or rank < best[0]):
            best = (rank, entry)
    if best is None:
        raise OSError(f"{name} {version} has no download for this computer.")
    entry = best[1]
    url = entry.get("url", "")
    sha256 = (entry.get("digests") or {}).get("sha256", "")
    if not url.startswith(_PYPI_FILES_HOST) or not sha256:
        raise ValueError(f"The download for {name} wasn't safe to use, so it wasn't kept.")
    return Release(version=version, published="", url=url, size=int(entry.get("size") or 0), sha256=sha256.lower())


def _swap_in(new_folder: str, target: str) -> None:
    """Make new_folder the add-on's folder. The old one is moved aside first and
    only deleted once the new one is in place, so a file that's in use can't
    leave the add-on half deleted: the old one comes back instead."""
    old = target + ".old"
    shutil.rmtree(old, ignore_errors=True)
    had_old = os.path.isdir(target)
    try:
        if had_old:
            os.replace(target, old)
        os.replace(new_folder, target)
    except OSError as error:
        if had_old and os.path.isdir(old) and not os.path.isdir(target):
            os.replace(old, target)
        raise OSError("Couldn't replace the installed files. Restart the app, or close anything using them, and try again.") from error
    shutil.rmtree(old, ignore_errors=True)
    if os.path.isdir(old):
        delete_what_can_be_deleted(old)  # What is still in use goes at the next start (finish_pending_removals).


def remove(addon_id: str) -> bool:
    """Deletes the add-on's folder. For an add-on of Python libraries that are already
    loaded, Windows won't delete files in use: it counts as uninstalled right away and
    the rest is deleted when the app starts next (finish_pending_removals); False
    then. Otherwise raises OSError if a file is in use."""
    path = folder(addon_id)
    addon = source(addon_id)
    if addon.python_packages:
        files = files_folder(addon_id)
        if files in sys.path:
            sys.path.remove(files)
    if not os.path.isdir(path):
        return True
    record = _record(addon_id)  # Read first: deleting starts with the files it can delete.
    try:
        shutil.rmtree(path)
    except OSError as error:
        if addon.python_packages and record is not None:
            # Only the libraries Windows has loaded stay; everything else goes now.
            delete_what_can_be_deleted(path)
            try:
                with open(os.path.join(path, _RECORD_FILE), "w", encoding="utf-8") as handle:
                    json.dump({**record, "removing": True}, handle)
            except OSError:
                logging.getLogger(__name__).debug("Ignored an error (addon_service.py line 610)", exc_info=True)
                pass
            else:
                return False
        raise OSError("Couldn't delete the files. Close anything using them and try again.") from error
    return True


def delete_what_can_be_deleted(path: str) -> None:
    """Deletes every file and folder under `path` that isn't in use (a library the app has loaded can't be deleted
    while it runs), so what is left behind is as small as it can be."""
    for here, subfolders, files in os.walk(path, topdown=False):
        for name in files:
            try:
                os.remove(os.path.join(here, name))
            except OSError:
                logging.getLogger(__name__).debug("In use, left for the next start: %s", name)
        for name in subfolders:
            try:
                os.rmdir(os.path.join(here, name))
            except OSError:
                pass  # Not empty: something in it is in use.


def installed_size(addon_id: str) -> int:
    """How many bytes one add-on takes up on disk. Slow with many files: call it away from the UI thread."""
    total = 0
    for root, _folders, files in os.walk(folder(addon_id)):
        for name in files:
            try:
                total += os.path.getsize(os.path.join(root, name))
            except OSError:
                logging.getLogger(__name__).debug("Ignored an error (addon_service.py line 625)", exc_info=True)
                pass
    return total


def total_installed_size() -> int:
    """How many bytes all the add-ons take up on disk: the add-ons themselves and what they downloaded (voices, language files, models).
    Not the small notes the app keeps there (the pictures of the tiles, the lists of voices, what the online services used), so
    with nothing installed this is 0. Slow with many files: call it away from the UI thread."""
    total = 0
    notes = {os.path.normcase(ICONS_DIR), os.path.normcase(ONLINE_SERVICES_DIR)}
    for root, subfolders, files in os.walk(ADDONS_DIR):
        subfolders[:] = [name for name in subfolders if os.path.normcase(os.path.join(root, name)) not in notes]
        for name in files:
            if name.endswith("_catalog.json"):
                continue
            try:
                total += os.path.getsize(os.path.join(root, name))
            except OSError:
                logging.getLogger(__name__).debug("Ignored an error (addon_service.py line 637)", exc_info=True)
                pass
    return total


def open_folder() -> None:
    folders.open_folder(ADDONS_DIR)


def download_file(
    url: str,
    path: str,
    size: int,
    sha256: str,
    on_progress: Callable[[float], None],
    is_cancelled: Callable[[], bool],
) -> None:
    """Downloads one file and checks it against its checksum. Slow. The caller gives
    an address that's under a data_url named in SOURCES. Raises Cancelled, or OSError /
    ValueError with a readable message."""
    _download(Release(version="", published="", url=url, size=size, sha256=sha256), path, on_progress, is_cancelled)


def _download(
    release: Release,
    path: str,
    on_progress: Callable[[float], None],
    is_cancelled: Callable[[], bool],
) -> None:
    import hashlib

    request = urllib.request.Request(release.url, headers={"User-Agent": web.USER_AGENT})
    digest = hashlib.sha256()
    try:
        with web.urlopen(request, timeout=30) as response, open(path, "wb") as handle:
            total = int(response.headers.get("Content-Length") or release.size or 0)
            done = 0
            while chunk := response.read(_DOWNLOAD_CHUNK):
                if is_cancelled():
                    raise Cancelled
                handle.write(chunk)
                digest.update(chunk)
                done += len(chunk)
                if total:
                    on_progress(min(done / total, 1.0))
    except (urllib.error.URLError, TimeoutError) as error:
        raise OSError(f"The download stopped{web.explain(error)}. Check your internet connection and try again.") from error
    if release.sha256 is not None and digest.hexdigest() != release.sha256:
        raise ValueError("The downloaded file didn't match its checksum, so it wasn't kept.")


def _unpack(archive_path: str, target: str) -> None:
    os.makedirs(target, exist_ok=True)
    if zipfile.is_zipfile(archive_path):
        with zipfile.ZipFile(archive_path) as archive:
            root = os.path.realpath(target)
            for name in archive.namelist():
                # A file named to land outside the target is never extracted.
                if not os.path.realpath(os.path.join(target, name)).startswith(root + os.sep):
                    raise ValueError("The downloaded file wasn't safe to unpack, so it wasn't kept.")
            archive.extractall(target)
    elif tarfile.is_tarfile(archive_path):
        with tarfile.open(archive_path) as archive:
            try:
                archive.extractall(target, filter="data")
            except tarfile.TarError as error:
                raise ValueError("The downloaded file wasn't safe to unpack, so it wasn't kept.") from error
    else:
        raise ValueError("The downloaded file wasn't a package this app can open, so it wasn't kept.")

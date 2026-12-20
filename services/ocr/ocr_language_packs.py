"""OCR language packs: which languages each OCR engine can read, and
installing / removing them. No Qt/UI code here: callers list packs, then
install or remove one by id (slow: off the main thread) and refresh.

RapidOCR's extra languages are model files downloaded from RapidOCR's own
model host into this app's data folder. Windows OCR's languages are
Windows features, added and removed through Windows itself, which needs
administrator permission.
"""
import logging
import base64
import hashlib
import os
import subprocess
import sys
import urllib.request
from collections.abc import Callable
from dataclasses import dataclass

from services.ocr import ocr_service, tesseract_files, tesseract_service
from services.system import folders, web
from services.ocr.ocr_service import RAPID_OCR, TESSERACT_OCR, WINDOWS_OCR

BUILT_IN = "built_in"
INSTALLED = "installed"
AVAILABLE = "available"



def engines_with_packs() -> list[str]:
    """The engines that can be used now and have language packs to manage."""
    available = ocr_service.available_engines()
    return [engine for engine in (RAPID_OCR, WINDOWS_OCR, TESSERACT_OCR) if engine in available]


# Languages Windows offers OCR for (each is a Windows feature named
# "Language.OCR~~~<tag>~0.0.1.0").
WINDOWS_OCR_LANGUAGE_TAGS = [
    "ar-SA", "bg-BG", "bs-Latn-BA", "cs-CZ", "da-DK", "de-DE", "el-GR", "en-GB", "en-US",
    "es-ES", "es-MX", "fi-FI", "fr-CA", "fr-FR", "hr-HR", "hu-HU", "it-IT", "ja-JP",
    "ko-KR", "nb-NO", "nl-NL", "pl-PL", "pt-BR", "pt-PT", "ro-RO", "ru-RU", "sk-SK",
    "sl-SI", "sr-Cyrl-RS", "sr-Latn-RS", "sv-SE", "tr-TR", "zh-CN", "zh-HK", "zh-TW",
]

# Installed sizes of Windows OCR packs, in bytes, as Windows lists them
# (Get-WindowsCapability, which only administrators can run, so they're
# kept here rather than asked for). They can differ a little between
# Windows versions.
_WINDOWS_OCR_SIZES = {
    "ar-SA": 1_055_438, "bg-BG": 462_552, "bs-Latn-BA": 503_966, "cs-CZ": 743_896,
    "da-DK": 440_268, "de-DE": 445_640, "el-GR": 535_104, "en-GB": 467_716,
    "en-US": 467_296, "es-ES": 487_464, "es-MX": 487_096, "fi-FI": 513_030,
    "fr-CA": 427_166, "fr-FR": 427_158, "hr-HR": 503_372, "hu-HU": 535_714,
    "it-IT": 485_922, "ja-JP": 3_398_536, "ko-KR": 7_890_408, "nb-NO": 466_648,
    "nl-NL": 500_622, "pl-PL": 642_658, "pt-BR": 519_496, "pt-PT": 519_076,
    "ro-RO": 490_350, "ru-RU": 512_916, "sk-SK": 536_250, "sl-SI": 447_222,
    "sr-Cyrl-RS": 571_348, "sr-Latn-RS": 602_080, "sv-SE": 451_022, "tr-TR": 519_790,
    "zh-CN": 4_779_900, "zh-HK": 7_513_186, "zh-TW": 7_513_160,
}
_WINDOWS_OCR_SIZES_LOWER = {tag.lower(): size for tag, size in _WINDOWS_OCR_SIZES.items()}

_DOWNLOAD_CHUNK = 64 * 1024
# Download sizes already asked for, by RapidOCR language id.
_remote_sizes: dict[str, int] = {}
_NO_WINDOW = 0x08000000  # CREATE_NO_WINDOW: no console flashing up.


@dataclass
class LanguagePack:
    id: str
    name: str
    # BUILT_IN (always there), INSTALLED or AVAILABLE.
    state: str


def packs(engine: str) -> list[LanguagePack]:
    if engine == RAPID_OCR:
        result = [
            LanguagePack(
                language.id,
                language.name,
                BUILT_IN if language.id == ocr_service.RAPID_OCR_BUILT_IN
                else AVAILABLE if ocr_service.needs_download(RAPID_OCR, language.id)
                else INSTALLED,
            )
            for language in ocr_service.RAPID_LANGUAGES
        ]
        return sorted(result, key=lambda pack: pack.name.lower())
    if engine == WINDOWS_OCR:
        # Packs are known by their full tag ("nb-NO"), whatever shorter
        # form Windows reports an installed one by ("nb").
        installed = {_full_windows_tag(tag): name for tag, name in ocr_service.languages(WINDOWS_OCR)}
        result = [LanguagePack(tag, name, INSTALLED) for tag, name in installed.items()]
        names = _windows_language_names([tag for tag in WINDOWS_OCR_LANGUAGE_TAGS if tag not in installed])
        result += [LanguagePack(tag, name, AVAILABLE) for tag, name in names]
        return sorted(result, key=lambda pack: pack.name.lower())
    if engine == TESSERACT_OCR:
        return _tesseract_packs()
    return []


def _tesseract_packs() -> list[LanguagePack]:
    """Every language Tesseract can be given: the ones that come with it (built in, they stay), the ones this
    app downloaded (installed) and the rest (available)."""
    own, downloaded = tesseract_service.own_languages(), tesseract_service.downloaded_languages()
    codes = set(tesseract_files.BY_CODE) | own | downloaded
    result = []
    for code in codes:
        state = INSTALLED if code in downloaded else BUILT_IN if code in own else AVAILABLE
        result.append(LanguagePack(code, tesseract_service.LANGUAGE_NAMES.get(code, code), state))
    return sorted(result, key=lambda pack: pack.name.lower())


def known_size(engine: str, pack: LanguagePack) -> int | None:
    """The pack's size in bytes, if it's known without asking the internet
    (it's on this PC, or was looked up before). None if not."""
    if engine == WINDOWS_OCR:
        return _WINDOWS_OCR_SIZES_LOWER.get(pack.id.lower())
    if engine == TESSERACT_OCR:
        if pack.state == INSTALLED:
            return _file_size(os.path.join(tesseract_service.PACKS_DIR, f"{pack.id}.traineddata"))
        known = tesseract_files.BY_CODE.get(pack.id)
        return known[0] if known else None
    if engine != RAPID_OCR:
        return None
    if pack.state == BUILT_IN:
        return _file_size(_built_in_rapid_model_path())
    if pack.state == INSTALLED:
        return _file_size(ocr_service.rapid_model_path(pack.id))
    return _remote_sizes.get(pack.id)


def look_up_size(engine: str, pack: LanguagePack) -> int | None:
    """Like known_size, but asks the download server if needed. Slow (up
    to a second or so): run it off the main thread."""
    size = known_size(engine, pack)
    if size is not None or engine != RAPID_OCR or pack.state != AVAILABLE:
        return size
    url, _ = ocr_service.rapid_model_source(pack.id)
    try:
        # Asking for just the first byte makes the server tell the full size.
        request = urllib.request.Request(url, headers={"Range": "bytes=0-0"})
        with web.urlopen(request, timeout=15) as response:
            content_range = response.headers.get("Content-Range") or ""
        size = int(content_range.rsplit("/", 1)[1])
    except (OSError, ValueError, IndexError):
        logging.getLogger(__name__).debug("Ignored an error (ocr_language_packs.py line 144)", exc_info=True)
        return None
    _remote_sizes[pack.id] = size
    return size


def needs_admin(engine: str) -> bool:
    """Whether installing or removing asks for administrator permission."""
    return engine == WINDOWS_OCR


def folder(engine: str) -> str | None:
    """Where engine's packs are kept, if it has such a folder."""
    if engine == RAPID_OCR:
        return ocr_service.RAPID_MODELS_DIR
    if engine == TESSERACT_OCR:
        return tesseract_service.PACKS_DIR
    if engine == WINDOWS_OCR and sys.platform == "win32":
        return os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "OCR")
    return None


def install(engine: str, pack_id: str, on_progress: Callable[[float], None]) -> None:
    """Slow. on_progress gets 0.0-1.0 when progress is known. Raises
    OSError / ValueError / RuntimeError with a readable message on failure."""
    if engine == RAPID_OCR:
        _download_rapid_language(pack_id, on_progress)
    elif engine == TESSERACT_OCR:
        _download_tesseract_language(pack_id, on_progress)
    elif engine == WINDOWS_OCR:
        _run_as_admin(f"Add-WindowsCapability -Online -Name '{_windows_capability(pack_id)}'")
    else:
        raise ValueError(f"No language packs for {engine}")


def remove(engine: str, pack_id: str) -> None:
    """Slow for Windows OCR. Raises like install()."""
    if engine == RAPID_OCR:
        ocr_service.forget_language(RAPID_OCR, pack_id)
        path = ocr_service.rapid_model_path(pack_id)
        if os.path.exists(path):
            os.remove(path)
    elif engine == TESSERACT_OCR:
        path = os.path.join(tesseract_service.PACKS_DIR, f"{pack_id}.traineddata")
        if os.path.exists(path):
            os.remove(path)
    elif engine == WINDOWS_OCR:
        _run_as_admin(f"Remove-WindowsCapability -Online -Name '{_windows_capability(pack_id)}'")
    else:
        raise ValueError(f"No language packs for {engine}")


def open_folder(engine: str) -> None:
    path = folder(engine)
    if path is None:
        return
    folders.open_folder(path)


# -- RapidOCR ----------------------------------------------------------------


def _built_in_rapid_model_path() -> str:
    import rapidocr

    return os.path.join(os.path.dirname(rapidocr.__file__), "models", "PP-OCRv6_rec_small.onnx")


def _file_size(path: str) -> int | None:
    try:
        return os.path.getsize(path)
    except OSError:
        logging.getLogger(__name__).debug("Ignored an error (ocr_language_packs.py line 219)", exc_info=True)
        return None


def _download_rapid_language(language_id: str, on_progress: Callable[[float], None]) -> None:
    """Checked against RapidOCR's published checksum, and only kept if it
    matches."""
    url, checksum = ocr_service.rapid_model_source(language_id)
    final_path = ocr_service.rapid_model_path(language_id)
    os.makedirs(os.path.dirname(final_path), exist_ok=True)
    partial_path = final_path + ".part"
    digest = hashlib.sha256()
    with web.urlopen(url, timeout=30) as response, open(partial_path, "wb") as handle:
        total = int(response.headers.get("Content-Length") or 0)
        done = 0
        while chunk := response.read(_DOWNLOAD_CHUNK):
            handle.write(chunk)
            digest.update(chunk)
            done += len(chunk)
            if total:
                on_progress(done / total)
    if digest.hexdigest().lower() != checksum.lower():
        os.remove(partial_path)
        raise ValueError("The downloaded file didn't match its checksum, so it wasn't kept.")
    os.replace(partial_path, final_path)


# -- Tesseract ------------------------------------------------------------------


def _download_tesseract_language(code: str, on_progress: Callable[[float], None]) -> None:
    """From the pinned tessdata_fast release, kept only if it matches the pinned checksum."""
    pinned = tesseract_files.BY_CODE.get(code)
    if pinned is None:
        raise ValueError(f"Unknown Tesseract language: {code}")
    size, checksum = pinned
    final_path = os.path.join(tesseract_service.PACKS_DIR, f"{code}.traineddata")
    os.makedirs(tesseract_service.PACKS_DIR, exist_ok=True)
    partial_path = final_path + ".part"
    digest = hashlib.sha256()
    with web.urlopen(tesseract_files.BASE_URL + f"{code}.traineddata", timeout=30) as response, open(partial_path, "wb") as handle:
        done = 0
        while chunk := response.read(_DOWNLOAD_CHUNK):
            handle.write(chunk)
            digest.update(chunk)
            done += len(chunk)
            on_progress(min(done / size, 1.0))
    if digest.hexdigest().lower() != checksum.lower():
        os.remove(partial_path)
        raise ValueError("The downloaded file didn't match its checksum, so it wasn't kept.")
    os.replace(partial_path, final_path)


# -- Windows OCR ---------------------------------------------------------------


def _full_windows_tag(tag: str) -> str:
    """The known full tag for a tag Windows reports, which can be shorter
    ("nb" for "nb-NO") or differently capitalized."""
    lower = tag.lower()
    for known in WINDOWS_OCR_LANGUAGE_TAGS:
        if known.lower() == lower:
            return known
    matches = [known for known in WINDOWS_OCR_LANGUAGE_TAGS if known.lower().startswith(lower + "-")]
    return matches[0] if len(matches) == 1 else tag


def _windows_capability(tag: str) -> str:
    if tag not in WINDOWS_OCR_LANGUAGE_TAGS and tag.lower() not in {t.lower() for t in WINDOWS_OCR_LANGUAGE_TAGS}:
        raise ValueError(f"Unknown Windows OCR language: {tag}")
    return f"Language.OCR~~~{tag}~0.0.1.0"


def _windows_language_names(tags: list[str]) -> list[tuple[str, str]]:
    if sys.platform != "win32":
        return [(tag, tag) for tag in tags]
    from winsdk.windows.globalization import Language

    return [(tag, Language(tag).display_name) for tag in tags]


def _run_as_admin(command: str) -> None:
    """Run a PowerShell command with administrator permission (Windows
    asks the user first) and wait for it."""
    if sys.platform != "win32":
        raise RuntimeError("Only available on Windows")
    inner = f"try {{ {command} -ErrorAction Stop | Out-Null; exit 0 }} catch {{ exit 1 }}"
    encoded = base64.b64encode(inner.encode("utf-16-le")).decode("ascii")
    outer = (
        "try { $p = Start-Process -FilePath powershell -Verb RunAs -Wait -PassThru -WindowStyle Hidden "
        f"-ArgumentList '-NoProfile -EncodedCommand {encoded}'; exit $p.ExitCode }} catch {{ exit 2 }}"
    )
    result = subprocess.run(
        ["powershell", "-NoProfile", "-Command", outer],
        capture_output=True,
        creationflags=_NO_WINDOW,
    )
    if result.returncode == 2:
        raise RuntimeError("Windows didn't get permission to make the change.")
    if result.returncode != 0:
        raise RuntimeError("Windows couldn't make the change. Check your internet connection and try again.")

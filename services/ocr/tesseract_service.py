"""Tesseract OCR: a free OCR program that is installed on the computer by itself (this app does not
include it). This looks for it in the usual places, or at the file the user chose, and reads pictures by
running it. No Qt/UI code here: callers ask where it is, which languages it has, and to read a picture."""
import io
import logging
import os
import shutil
import subprocess
import sys
import threading

from PIL import Image

from constants import OCR_MODELS_DIR

# Where the user said it is (empty: look in the usual places).
_custom_path = ""
_found: str | None = None
_found_looked = False
# Whether a working Tesseract was ever found (saved with the settings): when it is gone later, the app says its
# file is missing, where for one never found it just isn't offered.
_seen = False
_seen_changed = False
_versions: dict[str, str | None] = {}
_lock = threading.Lock()

_TIMEOUT_SECONDS = 20
# How the page is read (Tesseract's page segmentation mode). 6 is one block of text, which suits a text box.
DEFAULT_PAGE_MODE = 6
# Each mode with its name and what it is for (as Tesseract describes them), in Tesseract's own order.
PAGE_MODES = [
    (0, "OSD only", "Orientation and script detection only, no text recognition."),
    (1, "Auto + OSD", "Automatic page segmentation with orientation and script detection."),
    (2, "Auto, no OSD, no block", "Automatic page segmentation but no OSD or block detection."),
    (3, "Fully auto, no OSD", "Fully automatic page segmentation, works well for most cases."),
    (4, "Single column", "Best for text arranged in a single column."),
    (5, "Single uniform block", "For text in a single uniform block without multiple columns."),
    (6, "Single uniform block of text", "Similar to 5, for a single block of text. The default here, it suits a text box."),
    (7, "Single text line", "Use when the area contains only one line of text."),
    (8, "Single word", "For areas with just one word."),
    (9, "Single word in circle", "For recognizing a single word in a circle."),
    (10, "Single character", "For recognizing individual characters."),
    (11, "Sparse text", "For text with large gaps or scattered text."),
    (12, "Sparse text + OSD", "Sparse text with orientation and script detection."),
    (13, "Raw line - no layout", "Raw line, no layout analysis."),
]
_page_mode = DEFAULT_PAGE_MODE
# Tesseract reads text best when letters are about 30 pixels tall, so a small picture is made bigger first.
_MIN_HEIGHT = 90
_MAX_UPSCALE = 4

# Language files downloaded by this app (Tesseract's own folder may not be writable, so they are kept here).
PACKS_DIR = os.path.join(OCR_MODELS_DIR, "tessdata")

DOWNLOAD_PAGE = "https://github.com/UB-Mannheim/tesseract/wiki"
SOURCE_PAGE = "https://github.com/tesseract-ocr/tesseract"

# Names for the language codes Tesseract's files use (others are shown by their code).
LANGUAGE_NAMES = {
    "eng": "English", "nor": "Norwegian", "swe": "Swedish", "dan": "Danish", "fin": "Finnish", "isl": "Icelandic",
    "deu": "German", "nld": "Dutch", "fra": "French", "spa": "Spanish", "ita": "Italian", "por": "Portuguese",
    "cat": "Catalan", "pol": "Polish", "ces": "Czech", "slk": "Slovak", "slv": "Slovenian", "hrv": "Croatian",
    "srp": "Serbian", "hun": "Hungarian", "ron": "Romanian", "bul": "Bulgarian", "ukr": "Ukrainian",
    "rus": "Russian", "ell": "Greek", "tur": "Turkish", "heb": "Hebrew", "ara": "Arabic", "fas": "Persian",
    "hin": "Hindi", "ben": "Bengali", "tam": "Tamil", "tel": "Telugu", "tha": "Thai", "vie": "Vietnamese",
    "ind": "Indonesian", "msa": "Malay", "jpn": "Japanese", "jpn_vert": "Japanese (vertical)", "kor": "Korean",
    "chi_sim": "Chinese (Simplified)", "chi_tra": "Chinese (Traditional)", "est": "Estonian", "lav": "Latvian",
    "lit": "Lithuanian", "afr": "Afrikaans", "eus": "Basque", "glg": "Galician", "gle": "Irish",
}
# Files in tessdata that are not languages to read.
_NOT_LANGUAGES = {"osd", "equ"}


def _default_places() -> list[str]:
    if sys.platform != "win32":
        return []
    places = []
    for variable in ("ProgramFiles", "ProgramFiles(x86)"):
        base = os.environ.get(variable)
        if base:
            places.append(os.path.join(base, "Tesseract-OCR", "tesseract.exe"))
    local = os.environ.get("LOCALAPPDATA")
    if local:
        places.append(os.path.join(local, "Programs", "Tesseract-OCR", "tesseract.exe"))
    places.append(r"C:\Tesseract-OCR\tesseract.exe")
    return places


def set_custom_path(path: str) -> None:
    """The tesseract.exe the user chose ("" goes back to looking in the usual places)."""
    global _custom_path
    _custom_path = path or ""
    forget()


def custom_path() -> str:
    return _custom_path


def forget() -> None:
    """Look again the next time it is asked for (Tesseract was installed or removed)."""
    global _found, _found_looked
    with _lock:
        _found, _found_looked = None, False


def page_mode() -> int:
    return _page_mode


def set_page_mode(mode: int) -> None:
    """How a picture is read (see PAGE_MODES). Anything that isn't one of them is the default."""
    global _page_mode
    _page_mode = mode if mode in {number for number, _name, _text in PAGE_MODES} else DEFAULT_PAGE_MODE


def was_seen() -> bool:
    return _seen


def set_seen(seen: bool) -> None:
    global _seen
    _seen = seen


def take_new_sighting() -> bool:
    """True once after Tesseract was found for the first time (so the settings can be saved with that)."""
    global _seen_changed
    changed, _seen_changed = _seen_changed, False
    return changed


def find_exe() -> str | None:
    """Where Tesseract is: the file the user chose, else the usual places, else wherever the PATH finds
    it. Only a file that works as Tesseract counts (some other program can be called tesseract.exe). None when
    it isn't there. Remembered until forget()."""
    global _found, _found_looked, _seen, _seen_changed
    with _lock:
        if _found_looked:
            return _found
        candidates = ([_custom_path] if _custom_path else []) + _default_places()
        found = next((path for path in candidates if os.path.isfile(path) and check(path)), None)
        if found is None:
            on_path = shutil.which("tesseract")
            found = on_path if on_path and check(on_path) else None
        _found, _found_looked = found, True
        if found is not None and not _seen:
            _seen, _seen_changed = True, True
        return found


def uninstaller() -> str | None:
    """Tesseract's own uninstall program, next to the Tesseract that was found (None if there isn't one)."""
    exe = find_exe()
    if exe is None:
        return None
    folder = os.path.dirname(exe)
    for name in ("tesseract-uninstall.exe", "unins000.exe", "uninstall.exe"):
        path = os.path.join(folder, name)
        if os.path.isfile(path):
            return path
    return None


# The package Windows' own installer program (winget) gets Tesseract from: the Windows build by UB Mannheim.
WINGET_ID = "UB-Mannheim.TesseractOCR"


def can_install() -> bool:
    """Whether Tesseract can be installed from here: Windows with its installer program (winget), and no Tesseract yet."""
    return sys.platform == "win32" and shutil.which("winget") is not None and find_exe() is None


def start_install() -> subprocess.Popen:
    """Starts installing Tesseract with winget, out of sight. The installer asks Windows for permission itself.
    Check the result with poll() and then look for Tesseract again. Raises OSError."""
    winget = shutil.which("winget") if sys.platform == "win32" else None
    if winget is None:
        raise OSError("Windows' installer program (winget) wasn't found.")
    logging.getLogger(__name__).info("Installing Tesseract with winget (%s)", WINGET_ID)
    return subprocess.Popen(
        [winget, "install", "-e", "--id", WINGET_ID, "--accept-source-agreements", "--accept-package-agreements"],
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )


def start_uninstaller() -> str:
    """Starts Tesseract's own uninstall program, which Windows asks permission for when it needs it. It runs
    on its own: look again afterwards. Returns the Tesseract that is being removed. Raises OSError."""
    path = uninstaller()
    exe = find_exe()
    if path is None or exe is None:
        raise OSError("Tesseract's uninstall program wasn't found.")
    if sys.platform != "win32":
        raise OSError("Only available on Windows.")
    os.startfile(path)  # The shell, so Windows can ask for the permission the uninstaller needs.
    return exe


def _run(arguments: list[str], data: bytes | None = None) -> subprocess.CompletedProcess:
    creation = subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0
    return subprocess.run(
        arguments, input=data, capture_output=True, timeout=_TIMEOUT_SECONDS, creationflags=creation, check=False
    )


def check(path: str) -> str | None:
    """The version line of the program at path, or None if it isn't Tesseract."""
    if path in _versions:
        return _versions[path]
    version = None
    try:
        answer = _run([path, "--version"])
        text = (answer.stdout or answer.stderr).decode("utf-8", "replace").strip()
        first = text.splitlines()[0] if text else ""
        if answer.returncode == 0 and first.lower().startswith("tesseract"):
            version = first
    except (OSError, subprocess.SubprocessError):
        version = None
    _versions[path] = version
    return version


def version() -> str | None:
    exe = find_exe()
    return check(exe) if exe else None


def _codes_in(folder: str) -> set[str]:
    try:
        names = os.listdir(folder)
    except OSError:
        return set()
    codes = {name[: -len(".traineddata")] for name in names if name.endswith(".traineddata")}
    return {code for code in codes if code not in _NOT_LANGUAGES and not code.startswith("backup")}


def own_languages() -> set[str]:
    """The language codes that come with the Tesseract that was found (its tessdata folder)."""
    exe = find_exe()
    if exe is None:
        return set()
    folder = os.path.join(os.path.dirname(exe), "tessdata")
    if os.path.isdir(folder):
        return _codes_in(folder)
    try:
        lines = _run([exe, "--list-langs"]).stdout.decode("utf-8", "replace").splitlines()
    except (OSError, subprocess.SubprocessError):
        return set()
    return {line.strip() for line in lines[1:] if line.strip() and line.strip() not in _NOT_LANGUAGES}


def downloaded_languages() -> set[str]:
    """The language codes this app downloaded."""
    return _codes_in(PACKS_DIR)


def languages() -> list[tuple[str, str]]:
    """The languages it can read, as (code, name): the ones that come with it and the ones downloaded here."""
    if find_exe() is None:
        return []
    codes = own_languages() | downloaded_languages()
    return sorted(((code, LANGUAGE_NAMES.get(code, code)) for code in codes), key=lambda item: item[1])


def recognize(image: Image.Image, language: str | None = None) -> str:
    """The text in a picture. language: a code from languages() (None: English, or the first there is).
    Raises RuntimeError with a readable message."""
    exe = find_exe()
    if exe is None:
        raise RuntimeError("Tesseract wasn't found. Set it up in Add-ons.")
    available = [code for code, _ in languages()]
    chosen = language if language in available else ("eng" if "eng" in available or not available else available[0])
    # A language only this app downloaded is read from its own folder.
    folder_option = ["--tessdata-dir", PACKS_DIR] if chosen not in own_languages() and chosen in downloaded_languages() else []
    picture = image.convert("RGB")
    if picture.height < _MIN_HEIGHT:
        scale = min(_MAX_UPSCALE, -(-_MIN_HEIGHT // picture.height))
        picture = picture.resize((picture.width * scale, picture.height * scale), Image.Resampling.LANCZOS)
    buffer = io.BytesIO()
    picture.save(buffer, format="PNG")
    try:
        answer = _run([exe, "stdin", "stdout", *folder_option, "-l", chosen, "--psm", str(_page_mode)], buffer.getvalue())
    except subprocess.TimeoutExpired as error:
        raise RuntimeError("Tesseract took too long to read the picture.") from error
    except OSError as error:
        raise RuntimeError(f"Tesseract couldn't be started: {error}") from error
    if answer.returncode != 0:
        detail = answer.stderr.decode("utf-8", "replace").strip().splitlines()
        raise RuntimeError(f"Tesseract couldn't read the picture{': ' + detail[-1] if detail else ''}.")
    text = answer.stdout.decode("utf-8", "replace")
    return "\n".join(line.strip() for line in text.splitlines() if line.strip())

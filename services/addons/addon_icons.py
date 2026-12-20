"""Icons for the Add-ons tiles: each is the picture the add-on's or service's own home page uses,
downloaded once and kept in the data folder. No Qt/UI code here: callers give a key and where it comes
from, and get a file path back (or None when there is no picture yet or it couldn't be downloaded)."""
import logging
import os
import urllib.parse
import urllib.request

from constants import ICONS_DIR
from services.system import web

_FOLDER = ICONS_DIR
_MAX_BYTES = 1_000_000
_MAGIC = (b"\x89PNG", b"\xff\xd8", b"GIF8", b"\x00\x00\x01\x00")

# The home page of each online service, by its key on the Add-ons tab.
SERVICE_SITES = {
    "windows_ocr": "microsoft.com",
    "translate": "translate.google.com",
    "voices": "cloud.google.com",
    "google_vision": "cloud.google.com",
    "deepl": "deepl.com",
    "microsoft": "azure.microsoft.com",
    "azure_voices": "azure.microsoft.com",
    "azure_vision": "azure.microsoft.com",
    "openai": "openai.com",
    "openai_voices": "openai.com",
    "openai_vision": "openai.com",
    "gemini": "gemini.google.com",
    "gemini_vision": "gemini.google.com",
    "claude": "claude.ai",
    "claude_vision": "claude.ai",
    "ollama": "ollama.com",
    "ollama_vision": "ollama.com",
    "elevenlabs_voices": "elevenlabs.io",
    "ocr_space": "ocr.space",
}


# Add-ons whose own logo is a picture in their repository, not their owner's picture: key -> where it is.
ICON_OVERRIDES = {
    "opusmt": "https://raw.githubusercontent.com/Helsinki-NLP/Opus-MT/master/img/opus_mt.png",
    "piper": "https://raw.githubusercontent.com/OHF-Voice/piper1-gpl/main/etc/logo.png",
    "argos": "https://raw.githubusercontent.com/argosopentech/argos-translate/master/img/icon.png",
    "rapidocr": "https://github.com/RapidAI/RapidOCR/releases/download/v1.1.0/Logov2_white.png",
}


def _file_key(key: str) -> str:
    """The name a kept picture has: its own, so a picture kept earlier from the owner's page isn't used."""
    return f"{key}-logo" if key in ICON_OVERRIDES else key


# Sites that host many things: their logo says nothing about the add-on, so a tile gets none from them.
_SHARED_HOSTS = ("huggingface.co", "www.huggingface.co", "pypi.org", "files.pythonhosted.org")


def host_of(page_url: str) -> str:
    return urllib.parse.urlparse(page_url if "//" in page_url else f"https://{page_url}").netloc.lower()


def source_name(page_url: str) -> str:
    """What a page's site is called, for the Source badge."""
    host = host_of(page_url).removeprefix("www.")
    return {"github.com": "GitHub", "huggingface.co": "Hugging Face", "pypi.org": "PyPI"}.get(host, host)


def cached_path(key: str, page_url: str | None = None) -> str | None:
    """The kept picture for a key, or None. With the home page given, a picture kept for a page that no
    longer counts (a shared site's logo) is deleted and not used."""
    path = os.path.join(_FOLDER, f"{_file_key(key)}.img")
    if page_url is not None and key not in ICON_OVERRIDES and _icon_url(page_url) is None:
        try:
            os.remove(path)
        except OSError:
            logging.getLogger(__name__).debug("Ignored an error (addon_icons.py line 59)", exc_info=True)
            pass
        return None
    return path if os.path.isfile(path) else None


def _icon_url(page_url: str) -> str | None:
    """Where the picture for a home page is: a GitHub owner's picture for a GitHub page, else the
    site's own icon. None for a site that hosts many things."""
    host = host_of(page_url)
    if host in _SHARED_HOSTS:
        return None
    parts = [part for part in urllib.parse.urlparse(page_url if "//" in page_url else f"https://{page_url}").path.split("/") if part]
    if host in ("github.com", "www.github.com") and parts:
        return f"https://github.com/{parts[0]}.png?size=64"
    return _favicon_url(host)


def _favicon_url(host: str) -> str:
    return f"https://www.google.com/s2/favicons?domain={host}&sz=64"


def fetch(key: str, page_url: str, site_logo: bool = False) -> str | None:
    """Downloads the picture for a home page, if there isn't one kept already. With site_logo, it is the
    logo of the site itself (for the Source badge) whatever the site. Slow: call it away from the UI
    thread. None when there is none or it couldn't be had."""
    path = cached_path(key, None if site_logo else page_url)
    if path:
        return path
    url = _favicon_url(host_of(page_url)) if site_logo else ICON_OVERRIDES.get(key) or _icon_url(page_url)
    if url is None:
        return None
    request = urllib.request.Request(url, headers={"User-Agent": web.USER_AGENT})
    try:
        with web.urlopen(request, 10) as response:  # Not urllib's own: a fresh Windows does not trust the certificates until web.py adds them.
            data = response.read(_MAX_BYTES)
        if not data.startswith(_MAGIC):
            return None
        os.makedirs(_FOLDER, exist_ok=True)
        path = os.path.join(_FOLDER, f"{_file_key(key)}.img")
        with open(path, "wb") as file:
            file.write(data)
    except (OSError, ValueError):
        logging.getLogger(__name__).debug("Ignored an error (addon_icons.py line 101)", exc_info=True)
        return None
    return path

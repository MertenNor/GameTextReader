"""A short report on the computer and the app, for when something doesn't work and
someone has to work out why: it's written to the log at startup, and the Debug Console
can copy it. No Qt/UI code here: the caller hands in what only the window can know
(the screens), and gets the report back as text.
"""
import platform
import struct
import sys

from constants import APP_DOCUMENTS_DIR, APP_TITLE, APP_VERSION
from services.addons import addon_service
from services.ocr import ocr_service
from services.speech import kokoro_service, online_voices, piper_service
from services.translation import online_translators, translation_service
from services.speech.voice_library_service import voice_library


def build(screens: list[str], windows_voices: int, extra: list[str] | None = None) -> str:
    """The report, as lines of text. extra is anything else the caller knows (the layout
    in use, the OCR language chosen, and so on)."""
    frozen = getattr(sys, "frozen", False)
    lines = [
        f"{APP_TITLE} {APP_VERSION} report",
        f"Running as: {'the built program' if frozen else 'Python source'} ({sys.executable})",
        f"Python {platform.python_version()}, {struct.calcsize('P') * 8}-bit",
        f"Windows: {platform.platform()}, {_edition()}",
        f"Data folder: {APP_DOCUMENTS_DIR}",
    ]
    lines += [f"{name}: {version}" for name, version in _libraries()]
    lines += screens or ["Screens: none found"]
    lines.append("Add-ons:")
    for addon in addon_service.sources():
        installed = addon_service.installed_version(addon.id)
        lines.append(f"  {addon.name}: {installed if installed else 'not installed'}")
    engines = [ocr_service.ENGINE_LABELS[engine] for engine in ocr_service.available_engines()]
    lines.append(f"OCR engines: {', '.join(engines) if engines else 'none'}")
    lines.append(f"Windows voices: {windows_voices}")
    lines.append(
        f"Piper voices downloaded: {len(piper_service.installed_keys()) if piper_service.is_installed() else 'Piper not installed'}"
    )
    lines.append(
        f"Kokoro voices downloaded: {len(kokoro_service.voice_keys()) if kokoro_service.is_installed() else 'Kokoro not installed'}"
    )
    lines.append(f"Custom voices: {len(voice_library.custom_voices)}")
    # Online services: only which are on and whose key is saved (the keys themselves are never written here).
    on = [f"{engine.LABEL} ({len(engine.added_keys())} voices added)" for engine in online_voices.ENGINES.values() if engine.is_installed()]
    lines.append(f"Online voices on: {', '.join(on) if on else 'none'}")
    saved = [name for name in online_translators.KEY_NAMES if online_translators.key(name) is not None]
    lines.append(f"Online keys saved: {', '.join(saved) if saved else 'none'}")
    if translation_service.is_available():
        downloaded = sum(
            translation_service.is_downloaded(pair)
            for translator_pairs in translation_service.ENGINE_PAIRS.values()
            for pair in translator_pairs
        )
        lines.append(f"Translation language files downloaded: {downloaded}")
    lines += extra or []
    return "\n".join(lines)


def _edition() -> str:
    try:
        return f"{platform.win32_edition()} edition"
    except (AttributeError, OSError):
        return "edition unknown"


def _libraries() -> list[tuple[str, str]]:
    """The versions of the libraries that are loaded already (asking for the others would
    load them just for this)."""
    found = []
    for label, module in (("PySide6", "PySide6"), ("NumPy", "numpy"), ("Pillow", "PIL")):
        loaded = sys.modules.get(module)
        version = getattr(loaded, "__version__", None) or getattr(loaded, "VERSION", None)
        if version:
            found.append((label, str(version)))
    return found

"""Shared layouts: reading the list of approved layouts, downloading one, working out what is in a layout (its Read
Areas with their hotkeys, its automations and a few tags), and packing a layout up to be sent in. No Qt/UI code here:
callers hand this service a layout file or an address and get plain data back, or an OSError saying why not.

The list is `layouts/index.json` in the repository named by LAYOUTS_REPO (see constants), read with no key. Each entry
says what the layout is and where its file is, with the file's checksum, so a downloaded file that isn't the one that
was approved is refused.
"""
import hashlib
import json
import logging
import os
import re
import urllib.parse
import urllib.request
from dataclasses import dataclass, field

from constants import APP_DOCUMENTS_DIR, LAYOUTS_REPO
from services.hotkeys import hotkey_layout
from services.system import web
from services.layouts.description_markup import english_hotkey, fit_limits

log = logging.getLogger(__name__)

RAW_URL = "https://raw.githubusercontent.com/{repo}/main/{path}"
INDEX_PATH = "layouts/index.json"
# Set to the path of an index file on this computer to browse that instead of the repository (for trying it out).
INDEX_OVERRIDE_ENV = "GAMETEXTREADER_LAYOUT_INDEX"
TIMEOUT = 15
# A layout bigger than this is refused: a Detection Area keeps a picture, so some are large, but not this large.
MAX_LAYOUT_BYTES = 20 * 1024 * 1024
# The most a small picture of a Detection Area is, in pixels, in the list (it is shown smaller than this).
THUMB_SIZE = (160, 48)

# The short text of a layout, for its tile in the Layout Browser: a line or two, so it is short.
SHORT_MAX_CHARS = 150
SHORT_MAX_LINES = 2  # The maker may start a new line, once.


def fit_short(text: str, typing: bool = False) -> str:
    """The short text cut down: at most SHORT_MAX_LINES lines (a line break starts the next), every run of spaces one space, and at
    most SHORT_MAX_CHARS characters. typing: it is being typed, so a space at the end of a line is kept (the next word comes after it)."""
    lines = []
    parts = (text or "").replace("\r", "").split("\n")
    # A line break past the last line is a space: the words go on in the last line.
    if len(parts) > SHORT_MAX_LINES:
        parts = [*parts[:SHORT_MAX_LINES - 1], " ".join(parts[SHORT_MAX_LINES - 1:])]
    for line in parts:
        words = " ".join(line.split())
        lines.append(words + (" " if typing and words and line.endswith(" ") else ""))
    joined = "\n".join(lines)
    if not typing:
        joined = joined.strip("\n")  # Empty lines at the start or the end are nothing: a text with only those is empty.
    return joined[:SHORT_MAX_CHARS]


# What a layout is for. Every submission picks one, and the browser can show one kind at a time.
CATEGORIES = ("Game", "Program", "Other")
# What an older list called them.
_OLD_CATEGORIES = {"Games": "Game", "Programs": "Program"}
# What a submission file says it is. It is plain text (JSON) in a file called .txt: GitHub takes a .txt on an issue but not a .json,
# and a text file can't hold a program the way an archive can.
SUBMISSION_FORMAT = "gametextreader-layout-submission"


@dataclass(frozen=True)
class AreaInfo:
    name: str
    kind: str  # "Read Area", "Quick Read Area" or "Clipboard".
    hotkey: str | None
    region: tuple[int, int, int, int] | None
    page: int = 0  # Which tab of the Read Areas editor it is on (see CatalogEntry.pages).
    voice: str | None = None  # The voice the area reads with (its name, like "Kokoro: Heart"), or None when it uses the one in use.


@dataclass(frozen=True)
class VersionInfo:
    """One version of a shared layout: its own file, which stays where it is when a newer version is shared."""

    version: int
    file: str
    sha256: str
    added: str = ""
    size: int = 0  # How many bytes its file is (0: not said).
    maker: str = ""  # The GitHub user name of who made this version ("": the maker of the layout).
    changelog: str = ""  # What changed in this version, in the words of a description ("": not said).


@dataclass(frozen=True)
class CatalogEntry:
    id: str
    name: str
    game: str
    maker: str  # The GitHub user name of who sent it in.
    description: str
    screen: dict | None  # {"width", "height"}, and "screens" when more than one.
    areas: list[AreaInfo]
    automations: list[str]  # In words: "Combo: Read All (hotkey NUMPAD 5)".
    tags: list[str]
    file: str  # Where the layout file is, from the top of the repository (or next to a local index).
    sha256: str
    added: str = ""
    category: str = "Other"  # One of CATEGORIES.
    version: int = 1  # The maker raises it when they send an update of the same layout.
    downloads: int = 0  # How many times it has been downloaded, as the list says.
    pages: list[str] = field(default_factory=lambda: ["Tab 1"])  # The names of the tabs the Read Areas are sorted into.
    addons: list[tuple[str, str]] = field(default_factory=list)  # (id, name) of each add-on it needs.
    text_rules: list[str] = field(default_factory=list)  # What its Text Rules do, in words.
    text_rules_detail: dict = field(default_factory=dict)  # Its Text Rules in full (see _text_rules_detail).
    short_description: str = ""  # A line or two for the layout's tile (the tile shows the start of the description when there is none).
    text_rules_note: str = ""  # What the maker says its Text Rules do for the layout.
    automations_note: str = ""  # What the maker says its automations do for the layout.
    translations: list[str] = field(default_factory=list)  # What each translating area translates, in words.
    uses: list[str] = field(default_factory=list)  # Voices, OCR engines and a translator it needs, in words.
    # Where each Detection Area's spot is on that screen, for the sketch: (x, y, width, height) each.
    detections: list[tuple[int, int, int, int]] = field(default_factory=list)
    detection_names: list[str] = field(default_factory=list)  # Their names, one for each spot above.
    detection_thumbs: list[str] = field(default_factory=list)  # A small picture of each (PNG as text), one for each spot above ("" for none).
    versions: list[VersionInfo] = field(default_factory=list)  # Every version, newest first (empty: only the one in `file`).
    size: int = 0  # How many bytes the file of the newest version is (0: the list does not say).
    extra: dict = field(default_factory=dict)
    version_downloads: dict = field(default_factory=dict)  # How many times each version was downloaded {version: count}, when the counter says.
    # Versions that were taken back: {"version", "to", "date"} each, and "reason" and "critical" when people who have it are told.
    withdrawn: list = field(default_factory=list)
    issue: int = 0  # The GitHub issue the layout was sent in with (its page there is where it can be read and commented on); 0: not known.

    def all_versions(self) -> list[VersionInfo]:
        """Every version that can be downloaded, newest first. The newest is the one this entry's `file` and `version` say."""
        same = next((item for item in self.versions if item.version == self.version), None)
        newest = VersionInfo(self.version, self.file, self.sha256, self.added, self.size, same.maker if same else "", same.changelog if same else "")
        older = [item for item in self.versions if item.version != self.version]
        return [newest, *sorted(older, key=lambda item: item.version, reverse=True)]

    def contributors(self) -> list[tuple[str, list[int]]]:
        """Who made versions of this layout, as (GitHub name, the versions they made): the maker of the layout first, then the others in the
        order they first helped. A version that does not say who made it was made by the maker of the layout."""
        found: dict[str, tuple[str, list[int]]] = {}
        if self.maker:
            found[self.maker.lower()] = (self.maker, [])
        for info in sorted(self.all_versions(), key=lambda item: item.version):
            who = info.maker or self.maker
            if who:
                found.setdefault(who.lower(), (who, []))[1].append(info.version)
        return list(found.values())


# -- what is in a layout ---------------------------------------------------------------------------


def summarize(layout: dict) -> dict:
    """What a layout holds, in the shape an index entry uses: its areas, its automations in words, its screen and a few
    short tags. `layout` is the layout file's contents."""
    areas = []
    for item in layout.get("areas", []):
        if not isinstance(item, dict):
            continue
        if item.get("read_clipboard"):
            kind = "Clipboard"
        elif item.get("area_type") == "read_area":
            kind = "Read Area"
        else:
            kind = "Quick Read Area"
        region = item.get("region") if kind != "Quick Read Area" else None  # A Quick Read Area has no box of its own (picked at every use).
        areas.append({
            "name": str(item.get("name", "")),
            "kind": kind,
            "hotkey": english_hotkey(item["hotkey"]) if item.get("hotkey") else None,
            "region": [int(v) for v in region] if isinstance(region, list) and len(region) == 4 else None,
            "page": item.get("page", 0) if isinstance(item.get("page", 0), int) else 0,
            "voice": str(item["voice"]) if item.get("voice") else None,
        })
    automations_data = layout.get("automations") or {}
    automations = []
    for combo in automations_data.get("area_combos", []):
        hotkey = f" (hotkey {english_hotkey(combo['hotkey'])})" if combo.get("hotkey") else ""
        automations.append(f"Combo: {combo.get('name', '')}{hotkey}")
    for detection in automations_data.get("detection_areas", []):
        automations.append(f"Detection Area: {detection.get('name', '')}")
    if automations_data.get("auto_monitor") and automations_data.get("auto_monitor_program"):
        automations.append(f"Starts monitoring with {automations_data['auto_monitor_program']}")

    def count(kind: str) -> int:
        return sum(1 for area in areas if area["kind"] == kind)

    tags = []
    for kind, plural in (("Read Area", "Read Areas"), ("Quick Read Area", "Quick Read Areas"), ("Clipboard", "Clipboard")):
        if count(kind):
            tags.append(f"{count(kind)} {plural if count(kind) != 1 else kind}" if kind != "Clipboard" else "Clipboard")
    combos = len(automations_data.get("area_combos", []))
    detections = len(automations_data.get("detection_areas", []))
    if combos:
        tags.append(f"{combos} Combo{'s' if combos != 1 else ''}")
    if detections:
        tags.append(f"{detections} Detection Area{'s' if detections != 1 else ''}")
    if automations_data.get("auto_monitor"):
        tags.append("Auto Monitoring")
    if any(item.get("translate") for item in layout.get("areas", []) if isinstance(item, dict)):
        tags.append("Translate")
    if (layout.get("text_replacement") or {}).get("rules"):
        tags.append("Text Replacement")
    spots = [
        item for item in automations_data.get("detection_areas", []) if isinstance(item.get("region"), list) and len(item["region"]) == 4
    ]
    # A Detection Area's spot is saved as (left, top, right, bottom), unlike a Read Area's (x, y, width, height): both are given as
    # (x, y, width, height), the way the sketches draw them.
    detections = []
    for item in spots:
        left, top, right, bottom = (int(v) for v in item["region"])
        detections.append([left, top, max(right - left, 1), max(bottom - top, 1)])
    detection_names = [str(item.get("name", "")) for item in spots]
    detection_thumbs = [_thumbnail_of(item.get("picture")) for item in spots]
    return {
        "screen": layout.get("screen"),
        "areas": areas,
        "pages": [str(name) for name in layout.get("pages") or []] or ["Tab 1"],
        "detections": detections,
        "detection_names": detection_names,
        "detection_thumbs": detection_thumbs,
        "automations": automations,
        "text_rules": _text_rules(layout),
        "text_rules_detail": _text_rules_detail(layout),
        "translations": _translations(layout),
        "addons": _addons(layout),
        "uses": _uses(layout),
        "tags": tags,
    }


# The Text Filters options, by their name in the layout file, in words (the ones that are on are said).
_FILTER_WORDS = {
    "char_normalization": "Fix OCR mix-ups",
    "letters_only": "Letters only",
    "ignore_usernames": "Skip chat names",
    "ignore_already_read": "Skip text already read",
    "ignore_gibberish": "Skip gibberish",
    "unit_detection": "Read units in full",
}


def _thumbnail_of(picture_data) -> str:
    """A small copy of a Detection Area's picture (kept in the layout as text), as text again: a PNG no larger than THUMB_SIZE. "" when
    there is no picture or it can't be read. It is for showing the area in lists, so the whole picture does not have to be in them."""
    if not picture_data or not isinstance(picture_data, str):
        return ""
    try:
        import base64
        import io

        from PIL import Image

        with Image.open(io.BytesIO(base64.b64decode(picture_data, validate=True)), formats=["PNG"]) as picture:
            small = picture.convert("RGB")
            small.thumbnail(THUMB_SIZE)
            buffer = io.BytesIO()
            small.save(buffer, format="PNG", optimize=True)
        return base64.b64encode(buffer.getvalue()).decode("ascii")
    except Exception:  # A picture that can't be read is just not shown.
        logging.getLogger(__name__).debug("Couldn't make a thumbnail of a Detection Area picture", exc_info=True)
        return ""


def _text_rules(layout: dict) -> list[str]:
    """What the layout's Text Rules do, in words: how many Text Replacement rules it has, and which Text Filters are on."""
    lines = []
    rules = (layout.get("text_replacement") or {}).get("rules") or []
    if rules:
        off = "" if (layout.get("text_replacement") or {}).get("enabled", True) else " (turned off)"
        lines.append(f"Text Replacement: {len(rules)} rule{'s' if len(rules) != 1 else ''}{off}")
    filters = layout.get("text_filters") or {}
    # "Fix OCR mix-ups" is on in every new layout, so it is only said when it was turned off: it is not something the maker chose.
    on = [words for key, words in _FILTER_WORDS.items() if key != "char_normalization" and filters.get(key)] if filters else []
    if filters and not filters.get("char_normalization", True):
        on.append("Fix OCR mix-ups turned off")
    ignored = [word for word in str(filters.get("ignored_words") or "").replace("\n", ",").split(",") if word.strip()]
    if ignored:
        on.append(f"{len(ignored)} ignored word{'s' if len(ignored) != 1 else ''}")
    if on:
        lines.append("Text Filters: " + ", ".join(on))
    return lines


MOST_RULES = 500


def _text_rules_detail(layout: dict) -> dict:
    """The Text Rules in full, for the window that shows them: {"replacements": [[find, replace], ...], "ignored_words": [...],
    "filters": [...]}. A rule that watches for a change is said in words in place of what it finds."""
    replacements = []
    for rule in ((layout.get("text_replacement") or {}).get("rules") or [])[:MOST_RULES]:
        if not isinstance(rule, dict):
            continue
        find, replace = str(rule.get("find") or ""), str(rule.get("replace") or "")
        if rule.get("change"):
            replacements.append([f"What follows \"{find}\" changes" if find else "The text changes", "Is read again"])
        else:
            replacements.append([find, replace])
    filters = layout.get("text_filters") or {}
    ignored = [word.strip() for word in str(filters.get("ignored_words") or "").replace("\n", ",").split(",") if word.strip()]
    return {
        "replacements": replacements,
        "ignored_words": ignored[:MOST_RULES],
        "filters": [words for key, words in _FILTER_WORDS.items() if filters.get(key)],
    }


def strip_translation_languages(layout: dict) -> None:
    """Takes the languages out of the areas of a layout that is shared: an area that translates keeps its Translate tick, and the person who
    opens the layout translates between the languages they set for themselves. Changes the layout it is given."""
    for area in layout.get("areas", []):
        if isinstance(area, dict):
            area["translate_from"] = area["translate_to"] = ""


def _translations(layout: dict) -> list[str]:
    """What each translating area translates, in words: "Subtitles: from Japanese to English". An area that names no
    language uses the ones set in the app's Settings, which the layout doesn't carry, so it says that."""
    from services.translation import translation_service

    def language(code: str, fallback: str) -> str:
        return translation_service.language_name(code) if code else fallback

    lines = []
    for item in layout.get("areas", []):
        if isinstance(item, dict) and item.get("translate"):
            lines.append(
                f"{item.get('name', '')}: from {language(str(item.get('translate_from') or ''), 'the language set in Settings')}"
                f" to {language(str(item.get('translate_to') or ''), 'the language set in Settings')}"
            )
    return lines


# The OCR engines a layout names, as the add-on (or built-in engine) that is behind each: (id, name).
_OCR_ADDONS = {
    "rapid_ocr": ("rapidocr", "RapidOCR"),
    "rapidocr": ("rapidocr", "RapidOCR"),
    "tesseract_ocr": ("tesseract", "Tesseract"),
    "tesseract": ("tesseract", "Tesseract"),
    "windows_ocr": ("windows_ocr", "Windows OCR"),
}


def _addons(layout: dict) -> list[list[str]]:
    """The add-ons a layout needs, as [id, name] each and each said once: the voice engines its areas speak with (Piper,
    Kokoro), the OCR engines they read with, and a translator when an area translates. A Windows voice needs none."""
    found: list[list[str]] = []

    def add(item: list[str]) -> None:
        if item not in found:
            found.append(item)

    for item in layout.get("areas", []):
        if not isinstance(item, dict):
            continue
        voice = str(item.get("voice") or "")
        for prefix, entry in (("Piper", ["piper", "Piper"]), ("Kokoro", ["kokoro", "Kokoro"])):
            if voice.startswith(prefix):
                add(entry)
        engine = str(item.get("ocr_engine") or "")
        if engine in _OCR_ADDONS:
            add(list(_OCR_ADDONS[engine]))
        elif engine:
            add([engine, engine.replace("_", " ").title()])
    if any(isinstance(item, dict) and item.get("translate") for item in layout.get("areas", [])):
        add(["translator", "Any translator"])
    return found


def screen_of(layout: dict, screens: list[tuple[int, int, int, int]], fallback: tuple[int, int]) -> dict:
    """The screen a layout is made for, worked out from the layout and the screens of the computer it was made on, so the maker
    never has to say. `screens` is each screen as (x, y, width, height) on the desktop. A layout whose boxes are all on one screen
    is for the size it says (or `fallback`, this computer's main screen, when it says none). One whose boxes are on several
    screens is for all of those together, side by side: their combined size, the first one's corner as its origin, and how many
    screens that is. Returns {"width", "height"} and, when more than one screen, "screens" (and "x", "y" when not at 0, 0)."""
    summary = summarize(layout)
    boxes = [tuple(area["region"]) for area in summary["areas"] if area.get("region")] + [tuple(item) for item in summary["detections"]]
    touched = [
        rect for rect in screens
        if any(bx < rect[0] + rect[2] and bx + bw > rect[0] and by < rect[1] + rect[3] and by + bh > rect[1] for bx, by, bw, bh in boxes)
    ]
    if len(touched) > 1:
        # Every screen from the first one to the last that has a box, so that a screen keeps its number (an unused one between counts too).
        in_order = sorted(screens)
        used = in_order[:max(in_order.index(rect) for rect in touched) + 1]
        left, top = min(r[0] for r in used), min(r[1] for r in used)
        found = {
            "width": max(r[0] + r[2] for r in used) - left, "height": max(r[1] + r[3] for r in used) - top, "screens": len(used),
            "monitors": [list(r) for r in used],
        }
        if left:
            found["x"] = left
        if top:
            found["y"] = top
        return found
    own = layout.get("screen")
    if isinstance(own, dict) and own.get("width") and own.get("height"):
        return {key: own[key] for key in ("width", "height", "screens", "monitors", "x", "y") if key in own}
    return {"width": fallback[0], "height": fallback[1]}


def voice_here(label: str, system_voices: list[str]) -> bool:
    """Whether a voice (its name, as an area of a layout names it) can be used on this computer. `system_voices` are the Windows voices
    there are here."""
    from services.speech.voice_library_service import voice_library

    return label in voice_library.available(system_voices)


def voice_missing_words(label: str) -> str:
    """Why a voice is not there, in a few words: a Piper or Kokoro voice comes with an add-on, the others are on the computer or not."""
    return "Missing add-on" if label.startswith(("Piper", "Kokoro")) else "This voice is not on this computer"


def addon_here(key: str) -> bool | None:
    """Whether what a layout needs (an id from its `addons`) is on this computer and ready to use. None: that can't be told."""
    import sys

    from services.addons import addon_service
    from services.ocr import online_ocr, tesseract_service
    from services.speech import kokoro_service, piper_service
    from services.translation import translation_service

    if key == "piper":
        return piper_service.is_installed()
    if key == "kokoro":
        return kokoro_service.is_installed()
    if key == "tesseract":
        return tesseract_service.find_exe() is not None
    if key == "windows_ocr":
        return sys.platform == "win32"
    if key == "translator":
        return bool(translation_service.available_engines())
    if key in online_ocr.SERVICE_OF:
        return online_ocr.is_installed(key)
    if any(source.id == key for source in addon_service.sources()):
        return addon_service.installed_version(key) is not None
    return None


def _uses(layout: dict) -> list[str]:
    """What a layout needs on the computer that opens it, in words: the voices its areas speak with, the OCR engines they
    read with, and a translator when an area translates. The same name is said once."""
    voices, engines, translates = [], [], False
    for item in layout.get("areas", []):
        if not isinstance(item, dict):
            continue
        if item.get("voice") and item["voice"] not in voices:
            voices.append(str(item["voice"]))
        if item.get("ocr_engine") and item["ocr_engine"] not in engines:
            engines.append(str(item["ocr_engine"]))
        translates = translates or bool(item.get("translate"))
    return [*(f"Voice: {voice}" for voice in voices), *(f"OCR engine: {engine}" for engine in engines), *(["Any translator"] if translates else [])]


def _size_of(raw) -> int:
    """The size in bytes an entry of the list says its file is (0 when it does not say)."""
    try:
        return max(0, int(raw.get("size") or 0))
    except (TypeError, ValueError):
        return 0


MAX_REASON_CHARS = 300


def _withdrawn_of(raw: dict) -> list[dict]:
    found = []
    for item in raw.get("withdrawn") or []:
        if isinstance(item, dict) and str(item.get("version", "")).isdigit():
            found.append({"version": int(item["version"]), "reason": str(item.get("reason") or "")[:MAX_REASON_CHARS],
                          "critical": bool(item.get("critical"))})
    return found


def go_back(entry: "CatalogEntry", have: int) -> dict | None:
    """Why a person who has version `have` should go back to the one that is shared ({"version", "reason", "critical"}), or None: only
    when theirs is newer than the shared one, was taken back, and the reviewer chose to tell people."""
    if have <= entry.version:
        return None
    return next((item for item in entry.withdrawn if item["version"] == have and item["reason"]), None)


def go_back_title(record: dict) -> str:
    """The short name for the status chips."""
    return "Critical Problem" if record["critical"] else "Problem Found"


def go_back_heading(record: dict, have: int) -> str:
    """The first line of the warning box."""
    return f"Developer found a {'serious ' if record['critical'] else ''}problem in Your Version (Version {have})"


def safe_version(shared: dict | None, version: int) -> int:
    """The version a layout can be shared as: a number that was taken back is not used again, or people who have the taken back one would
    think they have this one. `shared`: the entry in the list that gets the new version."""
    if not shared:
        return version
    taken = [int(item.get("version", 0)) for item in shared.get("withdrawn") or [] if isinstance(item, dict)]
    if not taken:
        return version
    if version in taken or int(shared.get("version", 1)) < version <= max(taken):
        return max(taken) + 1
    return version


def format_size(size: int) -> str:
    """A file size in words: "850 bytes", "12.4 KB", "1.2 MB". Nothing ("") when it is not known."""
    if size <= 0:
        return ""
    if size < 1024:
        return f"{size} bytes"
    if size < 1024 * 1024:
        return f"{size / 1024:.1f} KB"
    return f"{size / (1024 * 1024):.1f} MB"


def _entry_from_dict(raw) -> CatalogEntry | None:
    """One entry of the list, or None when it is missing something it needs (it is then left out)."""
    if not isinstance(raw, dict):
        return None
    file, sha = str(raw.get("file") or ""), str(raw.get("sha256") or "").lower()
    name = str(raw.get("name") or "").strip()
    if not (file and name and len(sha) == 64) or ".." in file.replace("\\", "/").split("/") or os.path.isabs(file):
        return None
    shared_keys = raw.get("hotkey_names") == hotkey_layout.MARK  # The keys are written by their place on the keyboard (see hotkey_layout).

    def keys(hotkey):
        return hotkey_layout.from_shared(hotkey) if shared_keys and hotkey else hotkey

    areas = []
    for item in raw.get("areas") or []:
        if isinstance(item, dict):
            region = item.get("region")
            areas.append(AreaInfo(
                str(item.get("name", "")),
                str(item.get("kind", "")),
                keys(item.get("hotkey")) or None,
                tuple(int(v) for v in region) if isinstance(region, list) and len(region) == 4 else None,
                item.get("page", 0) if isinstance(item.get("page", 0), int) else 0,
                str(item["voice"]) if item.get("voice") else None,
            ))
    screen = raw.get("screen") if isinstance(raw.get("screen"), dict) else None
    try:
        version = max(1, int(raw.get("version") or 1))
    except (TypeError, ValueError):
        version = 1
    try:
        downloads = max(0, int(raw.get("downloads") or 0))
    except (TypeError, ValueError):
        downloads = 0
    detections = [
        tuple(int(v) for v in region)
        for region in raw.get("detections") or []
        if isinstance(region, list) and len(region) == 4
    ]
    versions = []
    for item in raw.get("versions") or []:
        if not isinstance(item, dict):
            continue
        old_file, old_sha = str(item.get("file") or ""), str(item.get("sha256") or "").lower()
        if not old_file or len(old_sha) != 64 or ".." in old_file.replace("\\", "/").split("/") or os.path.isabs(old_file):
            continue
        try:
            versions.append(VersionInfo(
                max(1, int(item.get("version") or 1)), old_file, old_sha, str(item.get("added") or ""), _size_of(item),
                str(item.get("maker") or ""), str(item.get("changelog") or ""),
            ))
        except (TypeError, ValueError):
            continue
    return CatalogEntry(
        id=str(raw.get("id") or name),
        name=name,
        game=str(raw.get("game") or ""),
        maker=str(raw.get("maker") or ""),
        description=str(raw.get("description") or ""),
        short_description=fit_short(str(raw.get("short_description") or "")),
        screen=screen,
        areas=areas,
        automations=[
            re.sub(r"\(hotkey (.+)\)$", lambda found: f"(hotkey {keys(found.group(1))})", str(item)) for item in raw.get("automations") or []
        ],
        tags=[str(item) for item in raw.get("tags") or []],
        file=file,
        sha256=sha,
        added=str(raw.get("added") or ""),
        category=_OLD_CATEGORIES.get(raw.get("category"), raw.get("category")) if _OLD_CATEGORIES.get(raw.get("category"), raw.get("category")) in CATEGORIES else "Other",
        version=version,
        downloads=downloads,
        detections=detections,
        detection_names=[str(item) for item in raw.get("detection_names") or []],
        detection_thumbs=[str(item) for item in raw.get("detection_thumbs") or []],
        uses=[str(item) for item in raw.get("uses") or []],
        translations=[str(item) for item in raw.get("translations") or []],
        text_rules=[str(item) for item in raw.get("text_rules") or []],
        text_rules_detail=raw.get("text_rules_detail") if isinstance(raw.get("text_rules_detail"), dict) else {},
        text_rules_note=str(raw.get("text_rules_note") or ""),
        automations_note=str(raw.get("automations_note") or ""),
        addons=[(str(item[0]), str(item[1])) for item in raw.get("addons") or [] if isinstance(item, list) and len(item) == 2],
        pages=[str(item) for item in raw.get("pages") or []] or ["Tab 1"],
        versions=versions,
        size=_size_of(raw),
        withdrawn=_withdrawn_of(raw),
        issue=int(raw["issue"]) if str(raw.get("issue") or "").isdigit() else 0,
    )


def parse_entry(raw: dict) -> CatalogEntry | None:
    """An entry of the list (as made by `make_entry`) as a CatalogEntry, or None when it is missing something it needs."""
    return _entry_from_dict(raw)


# -- the list, and downloading one ---------------------------------------------------------------


def _local_index() -> str | None:
    path = os.environ.get(INDEX_OVERRIDE_ENV, "")
    return path if path and os.path.isfile(path) else None


def load_index(repo: str = LAYOUTS_REPO) -> list[CatalogEntry]:
    """The approved layouts. Raises OSError when the list can't be read."""
    local = _local_index()
    try:
        if local:
            with open(local, encoding="utf-8") as handle:
                data = json.load(handle)
        else:
            request = urllib.request.Request(RAW_URL.format(repo=repo, path=INDEX_PATH), headers={"User-Agent": web.USER_AGENT})
            with web.urlopen(request, TIMEOUT) as response:
                data = json.load(response)
    except ValueError as error:
        raise OSError("The list of layouts could not be read") from error
    if not isinstance(data, dict) or not isinstance(data.get("layouts"), list):
        raise OSError("The list of layouts is not in the form expected")
    # A hidden layout (the reviewer hid it) is not offered. People who have it already keep it.
    return [entry for entry in (_entry_from_dict(item) for item in data["layouts"] if not (isinstance(item, dict) and item.get("hidden"))) if entry is not None]


def download(entry: CatalogEntry, destination: str, repo: str = LAYOUTS_REPO, version: int | None = None) -> str:
    """Saves a layout's file to `destination` (a path) after checking it is the file that was approved, and gives the
    path. `version` picks an older version (None: the newest). Raises OSError when it can't be had or is not the approved file."""
    wanted = next((item for item in entry.all_versions() if version is None or item.version == version), None)
    if wanted is None:
        raise OSError("This version of the layout is not shared")
    local = _local_index()
    try:
        if local:
            # The same place under the folder of the local list as it is under the layouts folder of the repository.
            relative = wanted.file.removeprefix("layouts/").split("/")
            with open(os.path.join(os.path.dirname(local), *relative), "rb") as handle:
                data = handle.read(MAX_LAYOUT_BYTES + 1)
        else:
            address = RAW_URL.format(repo=repo, path=urllib.parse.quote(wanted.file))
            request = urllib.request.Request(address, headers={"User-Agent": web.USER_AGENT})
            with web.urlopen(request, TIMEOUT) as response:
                data = response.read(MAX_LAYOUT_BYTES + 1)
    except ValueError as error:
        raise OSError("The layout could not be downloaded") from error
    if len(data) > MAX_LAYOUT_BYTES:
        raise OSError("The layout file is too large")
    if hashlib.sha256(_same_lines(data)).hexdigest() != wanted.sha256:
        raise OSError("The downloaded file is not the one that was approved, so it was not used")
    with open(destination, "wb") as handle:
        handle.write(data)
    return destination


def download_to_use(entry: CatalogEntry, destination: str, repo: str = LAYOUTS_REPO, version: int | None = None) -> str:
    """Downloads a layout (see `download`) and notes where it came from. When it replaces a copy where the person chose their own
    program to start monitoring with (or turned that off), their choice is put into the new file."""
    before = origin_of(destination)
    if before is not None and before.get("id") != entry.id:
        before = None  # Another layout that had the same file name.
    have = _program_choice(destination) if before else None
    download(entry, destination, repo, version)
    makers = _program_choice(destination)
    remember_download(destination, entry, version)
    if makers is None:
        return destination
    old_makers = before.get("maker_program") if before else None
    own = have is not None and old_makers is not None and have != old_makers
    if own:
        set_program_choice(destination, have)
    _note(destination, "maker_program", makers)
    # Not asked about the program again when the person has chosen, or the maker's program is the one asked about before.
    if before and before.get("program_checked") and (own or old_makers == makers):
        mark_program_checked(destination)
    return destination


def _program_choice(path: str) -> list | None:
    """[whether monitoring starts with a program, the program] of the layout file at `path`, or None when it can't be read."""
    try:
        with open(path, encoding="utf-8") as handle:
            automations = json.load(handle).get("automations") or {}
        return [bool(automations.get("auto_monitor")), str(automations.get("auto_monitor_program") or "")]
    except (OSError, ValueError, AttributeError):
        return None


def set_program_choice(path: str, choice: list) -> None:
    """Writes [whether monitoring starts with a program, the program] into the layout file at `path`, and nothing else."""
    try:
        with open(path, encoding="utf-8") as handle:
            layout = json.load(handle)
        automations = layout.get("automations") or {}
        automations["auto_monitor"], automations["auto_monitor_program"] = choice
        layout["automations"] = automations
        with open(path, "w", encoding="utf-8") as handle:
            json.dump(layout, handle, indent=2, ensure_ascii=False)
    except (OSError, ValueError, AttributeError):
        logging.getLogger(__name__).warning("Couldn't write the chosen program into a layout", exc_info=True)


EDITED = "edited"  # What the note of a download holds instead of a checksum when the file has the person's own changes.


def edited_since_download(path: str, entry: "CatalogEntry | None" = None) -> bool | None:
    """Whether the file at `path` is not as it was when it was downloaded (fitted to this screen does not count): True when the person
    changed it, None when that is not known (it was not downloaded). A download from before this was noted has no checksum: with the
    shared layout's `entry` it is the file of that version as it is, or else taken as changed (it may only have been fitted to the screen)."""
    origin = origin_of(path)
    if origin is None:
        return None
    if not origin.get("sha"):
        if entry is None or entry.id != origin.get("id"):
            return None
        wanted = next((item for item in entry.all_versions() if item.version == int(origin.get("version", 1) or 1)), None)
        try:
            if wanted is not None and wanted.sha256 and sha256_of(path) == wanted.sha256:
                note_untouched(path)
                return False
        except OSError:
            return None
        return True
    if origin["sha"] == EDITED:
        return True
    try:
        return sha256_of(path) != origin["sha"]
    except OSError:
        return None


def note_untouched(path: str) -> None:
    """Says the file at `path` is as it should be now (after the program itself changed it, for example by fitting it to the screen)."""
    try:
        _note(path, "sha", sha256_of(path))
    except OSError:
        pass


def note_edited(path: str) -> None:
    """Says the file at `path` holds the person's own changes."""
    _note(path, "sha", EDITED)


def remember_download_keeping(path: str, entry: CatalogEntry, version: int | None = None) -> None:
    """Like remember_download, for a file the program wrote itself over a copy that was downloaded: what was noted about the program
    the layout starts monitoring with stays."""
    before = origin_of(path) if (origin_of(path) or {}).get("id") == entry.id else None
    remember_download(path, entry, version)
    for key in ("maker_program", "program_checked"):
        if before and before.get(key) is not None:
            _note(path, key, before[key])


def _note(path: str, key: str, value) -> None:
    """Adds to the note of where the file at `path` came from."""
    origins = _read_origins()
    origin = origins.get(_origin_key(path))
    if not isinstance(origin, dict):
        return
    origin[key] = value
    try:
        with open(ORIGINS_FILE, "w", encoding="utf-8") as handle:
            json.dump(origins, handle, indent=2, ensure_ascii=False)
    except OSError:
        logging.getLogger(__name__).debug("Couldn't add to a download note", exc_info=True)


# -- downloads that have a newer version ---------------------------------------------------------------------------------

ORIGINS_FILE = os.path.join(APP_DOCUMENTS_DIR, "layout_origins.json")  # Which shared layout and version each download came from.


def _origin_key(path: str) -> str:
    return os.path.normcase(os.path.abspath(path))


origin_key = _origin_key  # The key a downloaded layout's path has in the notes of where it came from.


def _read_origins() -> dict:
    try:
        with open(ORIGINS_FILE, encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, ValueError):
        return {}
    return data if isinstance(data, dict) else {}


def remember_download(path: str, entry: CatalogEntry, version: int | None = None) -> None:
    """Notes which shared layout (and which version of it, the newest unless `version` says) the file at `path` was downloaded
    from. The layout file itself is not touched. Downloading to the same path again replaces the note."""
    origins = _read_origins()
    # Along with where it came from: what the list says about it (who made it, the words, its page on GitHub), so My Layouts can show it
    # without the internet.
    origins[_origin_key(path)] = {
        "id": entry.id, "version": version or entry.version, "name": entry.name, "maker": entry.maker, "category": entry.category,
        "people": [[login, versions] for login, versions in entry.contributors()], "short": entry.short_description,
        "description": entry.description, "issue": entry.issue,
    }
    try:
        origins[_origin_key(path)]["sha"] = sha256_of(path)  # To tell later whether the person changed the file.
    except OSError:
        pass
    try:
        os.makedirs(os.path.dirname(ORIGINS_FILE), exist_ok=True)
        with open(ORIGINS_FILE, "w", encoding="utf-8") as handle:
            json.dump(origins, handle, indent=2, ensure_ascii=False)
    except OSError:
        logging.getLogger(__name__).warning("Couldn't note where a layout was downloaded from", exc_info=True)


def updates_for(entries: list[CatalogEntry]) -> list[tuple[str, CatalogEntry, int]]:
    """The downloaded layouts that have a newer version shared, or whose version was taken back (see go_back): (the path of the file,
    the entry as it is shared now, the version downloaded) each. A layout whose file is gone is left out (and forgotten), and so is one that is not in the list any more."""
    origins = _read_origins()
    by_id = {entry.id: entry for entry in entries}
    found, kept = [], {}
    for key, origin in origins.items():
        if not isinstance(origin, dict) or not os.path.exists(key):
            continue
        kept[key] = origin
        entry = by_id.get(str(origin.get("id", "")))
        have = int(origin.get("version", 1) or 1)
        if entry is not None and (entry.version > have or go_back(entry, have)):
            found.append((key, entry, have))
    if len(kept) != len(origins):
        try:
            with open(ORIGINS_FILE, "w", encoding="utf-8") as handle:
                json.dump(kept, handle, indent=2, ensure_ascii=False)
        except OSError:
            pass
    return found


def all_origins() -> dict:
    """The notes of every download, by the key of the file's path (see origin_key)."""
    return _read_origins()


def origin_of(path: str) -> dict | None:
    """What the app noted when the file at `path` was downloaded: {"id", "version", "name"}, or None when it was not downloaded."""
    found = _read_origins().get(_origin_key(path))
    return found if isinstance(found, dict) else None


def program_check_needed(path: str) -> bool:
    """Whether the layout at `path` was downloaded and the person has not yet been asked about the program it starts monitoring with."""
    origin = origin_of(path)
    return origin is not None and not origin.get("program_checked")


def mark_program_checked(path: str) -> None:
    """Notes that the person was asked about the program of the layout at `path` (it is asked once)."""
    _note(path, "program_checked", True)


def forget_origin(path: str) -> None:
    """Throws away the note of where the file at `path` came from (when the file is deleted)."""
    origins = _read_origins()
    if origins.pop(_origin_key(path), None) is not None:
        try:
            with open(ORIGINS_FILE, "w", encoding="utf-8") as handle:
                json.dump(origins, handle, indent=2, ensure_ascii=False)
        except OSError:
            logging.getLogger(__name__).debug("Couldn't forget a download note", exc_info=True)


def download_origin_known(path: str) -> bool:
    """Whether the file at `path` was downloaded from the Layout Browser (the app has a note of where it came from)."""
    return _origin_key(path) in _read_origins()


def downloaded_ids() -> set[str]:
    """The ids of the shared layouts that are downloaded (their file is still there). The Layout Browser does not list these: they are
    in My Layouts."""
    from constants import LAYOUTS_DIR

    root = os.path.normcase(os.path.abspath(LAYOUTS_DIR))
    # Only a copy in the layouts folder counts: one left in an old place is not listed in My Layouts, so the browser still offers the layout.
    return {
        str(origin.get("id")) for key, origin in _read_origins().items()
        if isinstance(origin, dict) and origin.get("id") and os.path.exists(key) and os.path.normcase(os.path.abspath(key)).startswith(root + os.sep)
    }


def rekey_origin(old_path: str, new_path: str) -> None:
    """A downloaded layout's file was moved: the note of where it came from follows it."""
    origins = _read_origins()
    note = origins.pop(_origin_key(old_path), None)
    if note is None:
        return
    origins[_origin_key(new_path)] = note
    try:
        with open(ORIGINS_FILE, "w", encoding="utf-8") as handle:
            json.dump(origins, handle, indent=2, ensure_ascii=False)
    except OSError:
        logging.getLogger(__name__).debug("Couldn't note that a download moved", exc_info=True)


def download_of(entry: CatalogEntry) -> tuple[str, int] | None:
    """The file and the version of a download of this shared layout that is still there, or None."""
    for key, origin in _read_origins().items():
        if isinstance(origin, dict) and origin.get("id") == entry.id and os.path.exists(key):
            return key, int(origin.get("version", 1) or 1)
    return None


def _same_lines(data: bytes) -> bytes:
    """The bytes with every line ending as a plain line feed, so the checksum is the same whether the file went through a system
    that writes Windows line endings (git can change them) or not. It is only text, so nothing else is changed."""
    return data.replace(b"\r\n", b"\n")


def sha256_of_bytes(data: bytes) -> str:
    """The same checksum, of a layout's bytes."""
    return hashlib.sha256(_same_lines(data)).hexdigest()


def make_entry(
    details: dict, layout: dict, maker: str, file: str, sha256: str, downloads: int, added: str, entry_id: str,
    versions: list[dict] | None = None, size: int = 0, issue: int = 0,
) -> dict:
    """An entry of the list for a shared layout, as the dict that is written to index.json. The parts the browser shows (its areas,
    automations, tags and so on) are worked out from the layout itself with `summarize`, not taken from what the sender wrote; the
    words come from `details` (name, game, category, version, description and the two notes). `versions` is every version of it, newest
    first, as {"version", "file", "sha256", "added"} each."""
    summary = summarize(layout)
    return {
        **({"versions": versions} if versions else {}),
        **({"size": size} if size > 0 else {}),
        **({"issue": issue} if issue > 0 else {}),
        "id": entry_id, "name": str(details["name"]).strip(), "game": str(details.get("game", "")).strip(), "category": details["category"],
        "maker": maker, "version": max(1, int(details.get("version", 1))), "downloads": downloads,
        "description": str(details.get("description", "")).strip(),
        "short_description": fit_short(str(details.get("short_description", ""))),
        "screen": summary["screen"], "areas": summary["areas"], "pages": summary["pages"], "detections": summary["detections"],
        "detection_names": summary["detection_names"], "detection_thumbs": summary["detection_thumbs"], "automations": summary["automations"], "translations": summary["translations"],
        "addons": summary["addons"], "text_rules": summary["text_rules"], "text_rules_detail": summary["text_rules_detail"],
        "text_rules_note": str(details.get("text_rules_note", "")).strip(), "automations_note": str(details.get("automations_note", "")).strip(),
        "uses": summary["uses"], "tags": summary["tags"], "file": file, "sha256": sha256, "added": added,
        **({"hotkey_names": hotkey_layout.MARK} if layout.get("hotkey_names") == hotkey_layout.MARK else {}),
    }


def sha256_of(path: str) -> str:
    """The checksum a layout's entry carries (see download): of the file with plain line feeds."""
    with open(path, "rb") as handle:
        return hashlib.sha256(_same_lines(handle.read())).hexdigest()


# -- sending one in ---------------------------------------------------------------------------------


def make_submission(
    layout_path: str, file_path: str, name: str, game: str, category: str, version: int, is_update: bool, description: str, screen: dict,
    text_rules_note: str = "", automations_note: str = "", leave=None, short_description: str = "", layout_data: dict | None = None,
    changelog: str = "", replaces_id: str = "", reviewer_note: str = "",
) -> dict:
    """Writes a layout and what is said about it into one text file (JSON), the file that is attached to the submission. The
    layout's screen is set to `screen` ({"width", "height"}). `is_update` says it replaces a layout the same person
    shared before (its name and maker say which). Returns the details written into it. Raises OSError (or ValueError for a file
    that is not a layout, or a category that is not one of CATEGORIES). `leave` (a LeaveOut) takes parts out of what is sent. `layout_data`:
    the layout itself, when it is not to be read from `layout_path` (a draft keeps its own copy of the layout). `replaces_id`: for an
    update of someone else's layout, the id of that layout in the shared list."""
    if category not in CATEGORIES:
        raise ValueError("Pick what the layout is for.")
    if layout_data is not None:
        layout = json.loads(json.dumps(layout_data))
    else:
        with open(layout_path, encoding="utf-8") as handle:
            layout = json.load(handle)
    if not isinstance(layout, dict) or layout.get("format") != "gametextreader-pyside":
        raise ValueError("This is not a layout made by this app. Open it and save it again first.")
    if leave is not None:
        from services.layouts.leave_out_service import leave_out

        layout = leave_out(layout, leave)
    layout["screen"] = screen
    strip_translation_languages(layout)
    # The file may come from another keyboard, or be a downloaded one that was never saved here: first this keyboard's names.
    old_keys = layout.pop(hotkey_layout.BLOCK, None)  # Not needed in a shared file: its keys are written by place, below.
    if layout.pop("hotkey_names", "") == hotkey_layout.MARK:
        hotkey_layout.convert_layout(layout, hotkey_layout.from_shared)
    else:
        hotkey_layout.localize(layout, old_keys)
    _english_hotkeys(layout)
    # Each key is written by the place it has on the keyboard (a key that is "\u00e6" here is "'" for a US keyboard), and whoever opens the
    # layout gets the name their own keyboard has for that place.
    hotkey_layout.convert_layout(layout, hotkey_layout.to_shared)
    layout["hotkey_names"] = hotkey_layout.MARK
    details = {
        "name": name.strip(),
        "game": game.strip(),
        "category": category,
        "version": max(1, int(version)),
        "is_update": bool(is_update),
        "description": fit_limits(description).strip(),
        "short_description": fit_short(short_description),
        "text_rules_note": text_rules_note.strip(),
        "automations_note": automations_note.strip(),
        "changelog": fit_limits(changelog).strip() if is_update else "",
        **summarize(layout),
    }
    if is_update and replaces_id:
        details["replaces_id"] = replaces_id
    if reviewer_note.strip():
        details["reviewer_note"] = reviewer_note.strip()[:1000]  # Only for the reviewer: never copied into the shared list.
    data = json.dumps({"format": SUBMISSION_FORMAT, "version": 1, "details": details, "layout": layout}, indent=2, ensure_ascii=False)
    if len(data.encode("utf-8")) > MAX_LAYOUT_BYTES:
        raise OSError("The layout is too large to send")
    with open(file_path, "w", encoding="utf-8") as handle:
        handle.write(data)
    return details


def _english_hotkeys(node) -> None:
    """Writes every hotkey in a layout with English key names, so a layout made on a keyboard in another language works on any
    other (a hotkey saved as "skift+f1" is "shift+f1"). Changes the layout it is given."""
    if isinstance(node, dict):
        for key, value in node.items():
            if isinstance(value, str) and value and (key == "hotkey" or key.endswith("_hotkey")):
                node[key] = english_hotkey(value)
            else:
                _english_hotkeys(value)
    elif isinstance(node, list):
        for item in node:
            _english_hotkeys(item)


def read_submission(data: bytes) -> tuple[dict, dict]:
    """Reads a submission file that came from someone else, from its bytes, and gives (details, layout). Nothing is saved or
    run: the bytes are only read as text and checked. Raises ValueError saying what is wrong when it isn't a submission that
    this app could have made, or is too large."""
    if len(data) > MAX_LAYOUT_BYTES:
        raise ValueError("The file is too large")
    try:
        text = data.decode("utf-8")
        whole = json.loads(text)
    except (UnicodeDecodeError, ValueError) as error:
        raise ValueError("The file is not plain text with a layout in it") from error
    if not isinstance(whole, dict) or whole.get("format") != SUBMISSION_FORMAT:
        raise ValueError("The file is not a layout submission")
    details, layout = whole.get("details"), whole.get("layout")
    if not isinstance(details, dict) or not isinstance(layout, dict) or layout.get("format") != "gametextreader-pyside":
        raise ValueError("The file does not have a layout and its details in the expected form")
    if details.get("category") not in CATEGORIES:
        raise ValueError("The file does not say what the layout is for")
    return details, layout


def submission_url(name: str, game: str, category: str, version: int, is_update: bool, screen: dict, repo: str = LAYOUTS_REPO, someone_elses: bool = False) -> str:
    """The address of GitHub's new-issue page for sending a layout in, with the form's fields filled in. The file is
    dragged into the form by the user: GitHub can't take a file from an address."""
    resolution = f"{screen['width']}x{screen['height']}"
    query = urllib.parse.urlencode({
        "template": "layout-submission.yml",
        "title": f"Layout: {name.strip()}",
        "name": name.strip(),
        "game": game.strip(),
        "category": category,
        "version": str(max(1, int(version))),
        "kind": "Update of someone else's layout" if is_update and someone_elses else "Update of a layout I shared before" if is_update else "A new layout",
        "resolution": resolution,
    })
    return f"https://github.com/{repo}/issues/new?{query}"

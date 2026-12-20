"""Layout save/load: turning the app's area setup into a JSON file and back.
No Qt/UI code here: callers hand this service plain snapshots and a file
path, and get plain snapshots back.

Two file shapes are understood on load:
- this app's own format (FORMAT_ID / SCHEMA_VERSION below)
- a layout file saved by the previous (Tkinter-based) version of this app,
  read only for its known fields - see _parse_legacy() for exactly what maps
  and what's deliberately dropped.
"""
import json
import os
import re
from dataclasses import dataclass, field, fields

from constants import PREVIOUS_VERSION_DOCUMENTS_DIR
from services.hotkeys import hotkey_layout
from services.automation.automation_service import automations_from_previous_version
from services.ocr.image_processing_service import ImageProcessingSettings
from services.automation.text_filter_service import TextFilterSettings
from services.speech.tts_service import SPEED_DEFAULT, SPEED_MAX, SPEED_MIN

FORMAT_ID = "gametextreader-pyside"
# 2: an area's "speed" became a percentage (100 = normal) instead of an
# unused 1-10 value.
SCHEMA_VERSION = 2

DEFAULT_SPEED = SPEED_DEFAULT

AREA_TYPE_QUICK_READ = "quick_read"
AREA_TYPE_READ_AREA = "read_area"


@dataclass
class AreaSnapshot:
    name: str
    area_type: str = AREA_TYPE_QUICK_READ
    hotkey: str | None = None
    region: tuple[int, int, int, int] | None = None  # x, y, width, height
    voice: str | None = None
    speed: int = DEFAULT_SPEED
    freeze_screen: bool = False
    minimize_before_capture: bool = False
    queue_next_scan: bool = False
    preprocess_enabled: bool = False
    processing_settings: ImageProcessingSettings = field(default_factory=ImageProcessingSettings)
    box_color: str | None = None  # "#RRGGBB"; None keeps a freshly picked one
    # Quick Read Areas: the frozen screen shows this area's image processing.
    process_freeze_screen: bool = False
    # Translate what this area reads. The languages are language codes; "" uses
    # the ones chosen in the translation settings (in Add-ons).
    translate: bool = False
    translate_from: str = ""
    translate_to: str = ""
    # Everything copied is read with this area's voice and speed (when its hotkey is pressed).
    read_clipboard: bool = False
    # What this area's text is, for the AI translators ("" uses the one in the translation settings).
    translate_hint: str = ""
    # The OCR engine this area reads with. "" uses the one chosen in Settings, for every area.
    ocr_engine: str = ""
    # Which page of the Read Areas editor a Read Area (a box) is on: a number from 0 (see LayoutSnapshot.pages).
    page: int = 0


@dataclass
class LayoutSnapshot:
    areas: list[AreaSnapshot]
    # The names of the pages the Read Areas are sorted into, in order.
    pages: list[str] = field(default_factory=lambda: ["Tab 1"])
    # This layout's Text Replacement rules, as
    # {"rules": [rule dicts]}. None: the file has none
    # saved yet (older layouts).
    text_replacement: dict | None = None
    # This layout's Text Filters settings (TextFilterSettings.to_dict()).
    # None: the file has none saved yet, so the defaults apply.
    text_filters: dict | None = None
    # This layout's automations (Automations.to_dict()). None: none saved.
    automations: dict | None = None
    # The screen the layout was made on: {"width": 1920, "height": 1080}. None: the file doesn't say.
    screen: dict | None = None
    # What the file says about its keys (see hotkey_layout.key_block). None: it says nothing.
    keys: dict | None = None


@dataclass
class ImportReport:
    """Only meaningful for an import from the previous version: what could not be carried over, in words for the
    user. A native load has nothing to report, since every field it wrote is one this app understands."""
    # (area name, the voice it had) for a voice that this app has no match for: the area uses the default voice.
    unmatched_voices: list[tuple[str, str]] = field(default_factory=list)
    # Settings of the old file that this app does not have (or cannot carry over), one sentence each.
    notes: list[str] = field(default_factory=list)


def layout_to_dict(snapshot: LayoutSnapshot) -> dict:
    """Exactly what save_native_layout() writes - also handy for telling
    whether anything changed since the last save."""
    data = {
        "format": FORMAT_ID,
        "version": SCHEMA_VERSION,
        "pages": list(snapshot.pages),
        "areas": [_area_to_dict(area) for area in snapshot.areas],
    }
    if snapshot.text_replacement is not None:
        data["text_replacement"] = snapshot.text_replacement
    if snapshot.text_filters is not None:
        data["text_filters"] = snapshot.text_filters
    if snapshot.automations is not None:
        data["automations"] = snapshot.automations
    if snapshot.screen is not None:
        data["screen"] = snapshot.screen
    return data


def save_native_layout(path: str, snapshot: LayoutSnapshot) -> dict | None:
    """Writes the layout. Returns what the file says about its keys now."""
    data = layout_to_dict(snapshot)
    keys = hotkey_layout.key_block(data, snapshot.keys)
    if keys is not None:
        data[hotkey_layout.BLOCK] = keys
    with open(path, "w", encoding="utf-8") as handle:
        json.dump(data, handle, indent=2, ensure_ascii=False)
    return keys


def load_layout(path: str) -> tuple[LayoutSnapshot, ImportReport | None]:
    with open(path, "r", encoding="utf-8") as handle:
        # Areas an older layout called "Auto Read N" are Quick Read Areas now (the names in automations too).
        data = json.loads(re.sub(r'"Auto Read (\d+)"', r'"Quick Read Area \1"', handle.read()))

    if data.get("format") == FORMAT_ID:
        if data.pop("hotkey_names", "") == hotkey_layout.MARK:
            # A shared layout: its keys are written by their place on the keyboard; here they get this keyboard's names.
            hotkey_layout.convert_layout(data, hotkey_layout.from_shared)
        else:
            hotkey_layout.localize(data, data.get(hotkey_layout.BLOCK))
        # A layout file written by hand or by another tool may say "numpad 6" for the key this app calls "num 6".
        hotkey_layout.convert_layout(data, _short_numpad_names)
        return _parse_native(data), None

    if "auto_read_areas" in data:
        snapshot, report = _parse_legacy(data, path)
        return snapshot, report

    raise ValueError("Unrecognized layout file.")


def layout_from_dict(data: dict) -> LayoutSnapshot:
    """A layout as the dict `layout_to_dict` gives (hotkeys already written the way this computer's keyboard calls them), back as a layout."""
    return _parse_native(data)


def _area_to_dict(area: AreaSnapshot) -> dict:
    return {
        "name": area.name,
        "area_type": area.area_type,
        "hotkey": area.hotkey,
        # A Quick Read Area has no box of its own: it is picked again at every use, so none is written (an older file that has one is
        # read, but the next save leaves it out, and it never makes the layout look changed).
        "region": list(area.region) if area.region is not None and area.area_type != AREA_TYPE_QUICK_READ else None,
        "voice": area.voice,
        "speed": area.speed,
        "freeze_screen": area.freeze_screen,
        "minimize_before_capture": area.minimize_before_capture,
        "process_freeze_screen": area.process_freeze_screen,
        "queue_next_scan": area.queue_next_scan,
        "preprocess_enabled": area.preprocess_enabled,
        "processing_settings": _processing_settings_to_dict(area.processing_settings),
        "box_color": area.box_color,
        "translate": area.translate,
        "translate_from": area.translate_from,
        "translate_to": area.translate_to,
        "translate_hint": area.translate_hint,
        "read_clipboard": area.read_clipboard,
        "ocr_engine": area.ocr_engine,
        "page": area.page,
    }


def _processing_settings_to_dict(settings: ImageProcessingSettings) -> dict:
    return {f.name: getattr(settings, f.name) for f in fields(ImageProcessingSettings)}


def _processing_settings_from_dict(data: dict | None) -> ImageProcessingSettings:
    if not data:
        return ImageProcessingSettings()
    known = {f.name for f in fields(ImageProcessingSettings)}
    # Older layouts stored a single "color_mask_color" instead of a list,
    # always filled in (red by default) even when the mask was never used.
    # Only carry it over when the mask was actually on, so an unused
    # placeholder doesn't show up as a picked color.
    if (
        "color_mask_colors" not in data
        and data.get("color_mask_color")
        and data.get("color_mask_enabled")
    ):
        data = {**data, "color_mask_colors": [data["color_mask_color"]]}
    # A real legacy file can have e.g. "threshold": null when thresholding is
    # off - skip Nones so a field like that keeps its dataclass default
    # instead of overwriting an int-typed field with None.
    return ImageProcessingSettings(
        **{key: value for key, value in data.items() if key in known and value is not None}
    )


def _parse_native(data: dict) -> LayoutSnapshot:
    # Before version 2, "speed" was a 1-10 value that never affected
    # speech, so every area simply starts at normal speed.
    speed_is_percent = data.get("version", 1) >= 2
    areas = []
    for area_data in data.get("areas", []):
        region_list = area_data.get("region")
        region = tuple(region_list) if region_list else None
        areas.append(
            AreaSnapshot(
                name=area_data["name"],
                # Older native files (before Read Areas existed) have no
                # "area_type" at all - everything they saved was a Quick
                # Read Area, so that's the correct default here too.
                area_type=area_data.get("area_type", AREA_TYPE_QUICK_READ),
                hotkey=area_data.get("hotkey"),
                region=region,
                voice=area_data.get("voice"),
                speed=_clamp_speed(area_data.get("speed")) if speed_is_percent else DEFAULT_SPEED,
                freeze_screen=area_data.get("freeze_screen", False),
                minimize_before_capture=area_data.get("minimize_before_capture", False),
                process_freeze_screen=area_data.get("process_freeze_screen", False),
                queue_next_scan=area_data.get("queue_next_scan", False),
                preprocess_enabled=area_data.get("preprocess_enabled", False),
                processing_settings=_processing_settings_from_dict(area_data.get("processing_settings")),
                box_color=area_data.get("box_color"),
                translate=area_data.get("translate", False),
                translate_from=area_data.get("translate_from", ""),
                translate_to=area_data.get("translate_to", ""),
                translate_hint=area_data.get("translate_hint", ""),
                read_clipboard=area_data.get("read_clipboard", False),
                ocr_engine=area_data.get("ocr_engine", ""),
                page=area_data.get("page", 0) if isinstance(area_data.get("page", 0), int) else 0,
            )
        )
    # A layout saved before the pages were called tabs has "Page 1" and so on.
    pages = [re.sub(r"^Page (\d+)$", r"Tab \1", str(name)) for name in data.get("pages", []) if str(name).strip()] or ["Tab 1"]
    return LayoutSnapshot(
        pages=pages,
        areas=areas,
        text_replacement=data.get("text_replacement"),
        text_filters=data.get("text_filters"),
        automations=data.get("automations"),
        screen=_valid_screen(data.get("screen")),
        keys=data.get(hotkey_layout.BLOCK) if isinstance(data.get(hotkey_layout.BLOCK), dict) else None,
    )


def _valid_screen(raw) -> dict | None:
    """The saved screen size as a clean dict, or None when it isn't there or doesn't make sense."""
    if not isinstance(raw, dict):
        return None
    try:
        width, height = int(raw.get("width", 0)), int(raw.get("height", 0))
    except (TypeError, ValueError):
        return None
    if not (100 <= width <= 20_000 and 100 <= height <= 20_000):
        return None
    valid = {"width": width, "height": height}
    # How many screens the layout spans (a layout that doesn't say is for one).
    try:
        screens = int(raw.get("screens", 1))
    except (TypeError, ValueError):
        screens = 1
    if 2 <= screens <= 8:
        valid["screens"] = screens
        monitors = _valid_monitors(raw.get("monitors"))
        if len(monitors) == screens:
            valid["monitors"] = monitors
    # Where the screen (or the first of the screens) starts on the desktop, when it is not at the corner.
    for key in ("x", "y"):
        try:
            value = int(raw.get(key, 0))
        except (TypeError, ValueError):
            value = 0
        if value and -20_000 <= value <= 20_000:
            valid[key] = value
    return valid


def _valid_monitors(raw) -> list[list[int]]:
    """The saved monitors as [x, y, width, height] each, or an empty list when any of them doesn't make sense."""
    if not isinstance(raw, list) or len(raw) > 8:
        return []
    found = []
    for item in raw:
        try:
            x, y, width, height = (int(value) for value in item)
        except (TypeError, ValueError):
            return []
        if not (100 <= width <= 20_000 and 100 <= height <= 20_000 and abs(x) <= 40_000 and abs(y) <= 40_000):
            return []
        found.append([x, y, width, height])
    return found


def monitor_rects(screen: dict | None) -> list[tuple[int, int, int, int]]:
    """Each monitor of a layout's screen as (x, y, width, height) on the desktop its boxes are placed on, in order from the left. A screen
    that doesn't say its monitors one by one is split into equal ones side by side."""
    if not screen:
        return []
    monitors = _valid_monitors(screen.get("monitors"))
    if monitors:
        return [tuple(item) for item in monitors]
    count = max(1, int(screen.get("screens") or 1))
    width, height = int(screen["width"]), int(screen["height"])
    x, y = int(screen.get("x") or 0), int(screen.get("y") or 0)
    return [(x + round(number * width / count), y, round(width / count), height) for number in range(count)]


def screen_size(snapshot: LayoutSnapshot) -> tuple[int, int] | None:
    """The width and height of the screen a layout was made on, or None when it doesn't say."""
    return (snapshot.screen["width"], snapshot.screen["height"]) if snapshot.screen else None


# The ways a layout made for another screen can be fitted to this one.
FIT_STRETCH = "stretch"  # Every box moves and resizes by the same share of the screen, sideways and up and down on their own.
FIT_INSIDE = "inside"  # One scale for both directions (the smaller one), centred: the whole layout is seen, with empty bars.
FIT_FILL = "fill"  # One scale for both directions (the bigger one), centred: what does not fit is cut off.
FIT_ANCHOR = "anchor"  # Boxes keep their size and their distance to the nearest edge (or the middle).
# (id, name, what it does in a few words, what is good and what is not)
FIT_MODES = [
    (FIT_STRETCH, "Scale to fit", "Every box keeps its place on the screen and is made smaller or larger to match. The shapes can change a little."),
    (FIT_INSIDE, "Keep the shape, fit inside", "Boxes keep their shape and nothing is cut off. Everything gets smaller, with empty bars."),
    (FIT_FILL, "Keep the shape, fill the screen", "Boxes keep their shape and are as large as can be. Boxes near the sides can end up off the screen."),
    (FIT_ANCHOR, "Keep the size, stick to the edge", "Boxes keep their exact size and their distance to the nearest edge, like a game's own menus."),
]
RECOMMENDED_FIT = FIT_STRETCH
# For a layout that spans several screens (see `screens` in its screen):
FIT_PICK = "pick"  # One of the layout's screens goes on one of yours; the boxes of the other screens are not placed.
FIT_SAME = "same"  # Each of the layout's screens goes on the one of yours with the same number; those you don't have are not placed.
FIT_MULTI = [
    (FIT_PICK, "Use one of its screens", "You choose which of the layout's screens goes on which of yours. Boxes on its other screens are not placed."),
    (FIT_SAME, "Use all its screens, one on each of yours", "Its screen 1 goes on your screen 1, 2 on 2 and so on, left to right, each fitted to that screen's size."),
]


def _placer(source: tuple[int, int], to_size: tuple[int, int], mode: str):
    """A function that moves a box (x, y, width, height) from a screen of the source size to one of the other size in this way."""
    src_w, src_h = source
    to_w, to_h = to_size
    fx, fy = to_w / src_w, to_h / src_h
    if mode == FIT_INSIDE or mode == FIT_FILL:
        scale = min(fx, fy) if mode == FIT_INSIDE else max(fx, fy)
        ox, oy = (to_w - src_w * scale) / 2, (to_h - src_h * scale) / 2
        return lambda x, y, w, h: (ox + x * scale, oy + y * scale, w * scale, h * scale)
    if mode == FIT_ANCHOR:
        def anchored(x, y, w, h):
            mx, my = x + w / 2, y + h / 2
            if mx < src_w / 3:
                nx = x
            elif mx > src_w * 2 / 3:
                nx = to_w - (src_w - x - w) - w
            else:
                nx = to_w / 2 + (x - src_w / 2)
            if my < src_h / 3:
                ny = y
            elif my > src_h * 2 / 3:
                ny = to_h - (src_h - y - h) - h
            else:
                ny = to_h / 2 + (y - src_h / 2)
            return nx, ny, w, h
        return anchored
    return lambda x, y, w, h: (x * fx, y * fy, w * fx, h * fy)


def _across(snapshot: LayoutSnapshot, screens: list[tuple[int, int, int, int]], mode: str, pick: int, target: int) -> int:
    """Moves the boxes of a layout that spans several screens onto this computer's screens (x, y, width, height each, left to right).
    With FIT_PICK the layout's screen number `pick` goes on this computer's screen number `target`, and the boxes that are on its other
    screens are not placed (they have no box until one is drawn). With FIT_SAME each of its screens goes on the one of this computer
    with the same number, starting at the screen of this computer that number `target` says (the others follow to the right of it; it is moved
    back when there are not enough screens after it), and the boxes of a screen this computer doesn't have are not placed."""
    monitors = monitor_rects(snapshot.screen)
    count = len(monitors)
    start = min(max(target, 0), max(len(screens) - count, 0)) if mode == FIT_SAME else 0

    def place(region):
        x, y, w, h = region
        cx, cy = x + w / 2, y + h / 2

        def away(number: int) -> float:  # How far the middle of the box is from a monitor (0: it is on it).
            mx, my, mw, mh = monitors[number]
            return max(mx - cx, 0, cx - (mx + mw)) + max(my - cy, 0, cy - (my + mh))

        index = min(range(count), key=away)
        if (mode == FIT_PICK and index != pick) or (mode == FIT_SAME and start + index >= len(screens)):
            return None
        tx, ty, tw, th = screens[target if mode == FIT_PICK else start + index]
        mx, my, mw, mh = monitors[index]
        fx, fy = tw / mw, th / mh
        return [round(tx + (x - mx) * fx), round(ty + (y - my) * fy), max(1, round(w * fx)), max(1, round(h * fy))]

    moved = 0
    for area in snapshot.areas:
        if area.region is not None and len(area.region) == 4:
            placed = place(area.region)
            area.region = tuple(placed) if placed else None
            moved += 1 if placed else 0
    for detection in (snapshot.automations or {}).get("detection_areas", []):
        region = detection.get("region")
        if region and len(region) == 4:
            left, top, right, bottom = region
            placed = place((left, top, right - left, bottom - top))
            detection["region"] = [placed[0], placed[1], placed[0] + placed[2], placed[1] + placed[3]] if placed else None
            moved += 1 if placed else 0
    if mode == FIT_PICK:
        tx, ty, tw, th = screens[target]
        new = {"width": tw, "height": th}
        origin = (tx, ty)
    else:
        used = screens[start:start + count]
        left, top = min(item[0] for item in used), min(item[1] for item in used)
        new = {"width": max(item[0] + item[2] for item in used) - left, "height": max(item[1] + item[3] for item in used) - top}
        if len(used) > 1:
            new.update(screens=len(used), monitors=[list(item) for item in used])
        origin = (left, top)
    if origin[0]:
        new["x"] = origin[0]
    if origin[1]:
        new["y"] = origin[1]
    snapshot.screen = new
    return moved


def scale_to_screen(
    snapshot: LayoutSnapshot, to_size: tuple[int, int], mode: str = FIT_STRETCH,
    screens: list[tuple[int, int, int, int]] | None = None, pick: int = 0, target: int = 0,
) -> int:
    """Moves and resizes every box of a layout (Read Areas, Quick Read Areas and Detection Areas) from the screen it was
    made on to a screen of another size, in the way `mode` says (see FIT_MODES), and says the layout is for that screen now.
    Returns how many boxes moved. A Detection Area keeps its picture, which is of the old size and may need picking again.
    Nothing happens for a layout that doesn't say its screen. `screens` is the screens of this computer and `target` the one of them to
    fit to (without `screens`: a screen of `to_size` at the desktop's corner). The ways FIT_PICK and FIT_SAME (for a layout that spans
    several screens) need `screens`; `pick` is the layout's screen for FIT_PICK."""
    source = screen_size(snapshot)
    if source is None:
        return 0
    if mode in (FIT_PICK, FIT_SAME):
        if not screens or int(snapshot.screen.get("screens", 1)) < 2:
            return 0
        return _across(snapshot, screens, mode, pick, min(target, len(screens) - 1))
    from_x, from_y = int(snapshot.screen.get("x") or 0), int(snapshot.screen.get("y") or 0)
    to_x = to_y = 0
    if screens:
        to_x, to_y, *to_size = screens[min(target, len(screens) - 1)]
        to_size = tuple(to_size)
    if source == to_size and (from_x, from_y) == (to_x, to_y):
        return 0
    place = _placer(source, to_size, mode)

    def moved_box(region):
        x, y, width, height = place(region[0] - from_x, region[1] - from_y, region[2], region[3])
        return [round(to_x + x), round(to_y + y), max(1, round(width)), max(1, round(height))]

    moved = 0
    for area in snapshot.areas:
        if area.region is not None and len(area.region) == 4:
            area.region = tuple(moved_box(area.region))
            moved += 1
    # A Detection Area's spot is saved as (left, top, right, bottom).
    for detection in (snapshot.automations or {}).get("detection_areas", []):
        region = detection.get("region")
        if region and len(region) == 4:
            left, top, right, bottom = region
            x, y, width, height = moved_box((left, top, right - left, bottom - top))
            detection["region"] = [x, y, x + width, y + height]
            moved += 1
    snapshot.screen = {"width": to_size[0], "height": to_size[1], **({"x": to_x} if to_x else {}), **({"y": to_y} if to_y else {})}
    return moved


@dataclass
class FitPreview:
    """What a way of fitting would do, without changing the layout: where the boxes would be, and which would be cut off."""

    screen: dict  # The screen it would be for now (what the picture is drawn on).
    boxes: list[tuple[int, int, int, int]]  # The Read Areas that have a box, as (x, y, width, height) on that screen.
    detections: list[tuple[int, int, int, int]]  # The Detection Areas' spots, as (x, y, width, height) on that screen.
    cut_off: list[str]  # The names of the boxes that are not wholly on the screen.
    not_placed: list[str]  # The names of the boxes that have no place on the screen (those of the layout's screens that are not used).


def preview_fit(
    snapshot: LayoutSnapshot, to_size: tuple[int, int], mode: str,
    screens: list[tuple[int, int, int, int]] | None = None, pick: int = 0, target: int = 0,
) -> FitPreview:
    """What fitting the layout in this way would do. The layout is not changed."""
    import copy

    clone = LayoutSnapshot(**{field.name: copy.deepcopy(getattr(snapshot, field.name)) for field in fields(snapshot)})
    scale_to_screen(clone, to_size, mode, screens, pick, target)
    screen = clone.screen or {"width": to_size[0], "height": to_size[1]}
    width, height = screen["width"], screen["height"]
    ox, oy = screen.get("x", 0), screen.get("y", 0)  # The picture starts where the screen (or the first screen) starts.
    cut_off, not_placed, boxes, detections = [], [], [], []
    names_before = {area.name for area in snapshot.areas if area.region is not None}

    def outside(x, y, w, h) -> bool:
        return x < 0 or y < 0 or x + w > width or y + h > height

    for area in clone.areas:
        if area.region is not None and len(area.region) == 4:
            x, y, w, h = area.region
            boxes.append((x - ox, y - oy, w, h))
            if outside(x - ox, y - oy, w, h):
                cut_off.append(area.name)
        elif area.name in names_before:
            not_placed.append(area.name)
    before = {str(item.get("name", "")) for item in (snapshot.automations or {}).get("detection_areas", []) if item.get("region")}
    for detection in (clone.automations or {}).get("detection_areas", []):
        region = detection.get("region")
        name = str(detection.get("name", ""))
        if region and len(region) == 4:
            x, y, right, bottom = region
            detections.append((x - ox, y - oy, right - x, bottom - y))
            if outside(x - ox, y - oy, right - x, bottom - y):
                cut_off.append(name)
        elif name in before:
            not_placed.append(name)
    return FitPreview(screen, boxes, detections, cut_off, not_placed)


def _parse_legacy(data: dict, path: str = "") -> tuple[LayoutSnapshot, ImportReport]:
    report = ImportReport()
    # One setting for every area in the previous version.
    queue_next_scan = not data.get("auto_read_areas", {}).get("stop_read_on_select", True)
    process_freeze = bool(data.get("process_freeze_screen", False))
    translating = bool(data.get("translation_enabled", False))
    areas = []
    # The Quick Read Areas first, then the regular ones (a Read Area has a box of its own).
    for area_type, items in (
        (AREA_TYPE_QUICK_READ, data.get("auto_read_areas", {}).get("areas", [])),
        (AREA_TYPE_READ_AREA, data.get("areas", [])),
    ):
        for area_info in items:
            coords = area_info.get("coords")
            quick = area_type == AREA_TYPE_QUICK_READ
            name = area_info.get("name") or ("Quick Read Area 1" if quick else "Read Area")
            voice, voice_known = _legacy_voice(area_info.get("voice"))
            if not voice_known:
                report.unmatched_voices.append((name, str(area_info.get("voice"))))
            areas.append(
                AreaSnapshot(
                    name=name,
                    area_type=area_type,
                    hotkey=normalize_legacy_hotkey(area_info["hotkey"]) if area_info.get("hotkey") else None,
                    region=_coords_to_region(coords) if coords else None,
                    voice=voice,
                    # Already a percentage (100 = normal), same as this app's.
                    speed=_clamp_speed(area_info.get("speed")),
                    freeze_screen=bool(area_info.get("freeze_screen", False)) if quick else False,
                    minimize_before_capture=False,
                    process_freeze_screen=process_freeze if quick else False,
                    queue_next_scan=queue_next_scan,
                    preprocess_enabled=bool(area_info.get("preprocess", False)),
                    processing_settings=_processing_settings_from_dict(area_info.get("settings")),
                    # The old file had one translation setting for everything. Each area translates; the languages
                    # are the ones chosen in the translation settings (the old names can't be matched reliably).
                    translate=translating,
                )
            )

    if translating:
        report.notes.append(
            "Translation was on. Every area translates now, from and to the languages chosen in the Translation "
            "tab: check them there."
        )
    # Read game units was the switch for the text replacement rules: the rules always come over, and the switch
    # follows it.
    rules_on = data.get("read_game_units") is not False
    old_automations = data.get("automations") or {}
    old_detections = old_automations.get("detection_areas", [])
    if any(item.get("hotkey") for item in old_detections):
        report.notes.append("Detection areas that had a hotkey of their own lost it.")
    if (old_automations.get("top_level_settings") or {}).get("monitor_clipboard"):
        report.notes.append(
            "Monitor Clipboard was on. This app does not have it, so a copied text no longer makes a Detection Area read again."
        )

    snapshot = LayoutSnapshot(
        areas=areas,
        # The previous version kept its rules outside its layouts;
        # rules None pulls those in.
        text_replacement={"rules": None, "enabled": rules_on},
        text_filters=TextFilterSettings.from_previous_version_layout(data).to_dict(),
        # Its detection pictures sat in a "detection images" folder, either
        # in its own Layouts folder or next to the layout file.
        automations=automations_from_previous_version(
            data.get("automations"),
            normalize_legacy_hotkey,
            path,
            [os.path.join(PREVIOUS_VERSION_DOCUMENTS_DIR, "Layouts"), os.path.dirname(path)],
        ),
    )
    return snapshot, report


def _legacy_voice(raw) -> tuple[str | None, bool]:
    """(the voice as this app names it, whether it could be matched). The previous version saved a Piper voice as
    "[Piper]:key" and a Kokoro voice as "[Kokoro]:key" (a custom one with "preset:" or "custom:" in front, which this
    app can't carry over); any other name is a Windows voice, kept as it is. No voice saved: nothing to match."""
    if not raw or not isinstance(raw, str):
        return None, True
    for prefix, engine in (("[Piper]:", "piper"), ("[Kokoro]:", "kokoro")):
        if raw.startswith(prefix):
            key = raw[len(prefix):]
            if key.startswith(("preset:", "custom:")):
                return None, False
            try:
                if engine == "piper":
                    from services.speech import piper_service as service
                else:
                    from services.speech import kokoro_service as service
                return service.label_for_key(key), True
            except Exception:
                return None, False
    return raw, True


def _clamp_speed(value) -> int:
    """A saved speed percentage, kept in range; anything missing or
    unreadable (the legacy format stores it as a string) means normal."""
    try:
        return max(SPEED_MIN, min(SPEED_MAX, int(value)))
    except (TypeError, ValueError):
        return DEFAULT_SPEED


def _coords_to_region(coords) -> tuple[int, int, int, int]:
    x1, y1, x2, y2 = coords
    return (int(x1), int(y1), int(x2) - int(x1), int(y2) - int(y1))


def _short_numpad_names(hotkey: str) -> str:
    return re.sub(r"numpad (?=\d|[*+./-]|enter)", "num ", hotkey)


_LEGACY_NUMPAD_SYMBOLS = {
    "numpad *": "num *", "numpad +": "num +", "numpad -": "num -",
    "numpad /": "num /", "numpad .": "num .", "numpad enter": "num enter",
}


def normalize_legacy_hotkey(raw: str) -> str:
    """Best-effort translation from the old app's (pynput-based) hotkey
    string spelling to this app's (keyboard/mouse-library-based) spelling.
    Only the numpad naming is known to systematically differ - everything
    else is passed through as-is and lives or dies on the real
    HotkeyService.register() call the caller makes with it, which safely
    no-ops on anything it doesn't recognize rather than registering the
    wrong key."""
    parts = []
    for raw_part in raw.strip().lower().split("+"):
        part = raw_part.strip()
        if part in _LEGACY_NUMPAD_SYMBOLS:
            part = _LEGACY_NUMPAD_SYMBOLS[part]
        elif part.startswith("numpad "):
            rest = part.removeprefix("numpad ")
            if rest.isdigit():
                part = f"num {rest}"
        parts.append(part)
    return "+".join(parts)

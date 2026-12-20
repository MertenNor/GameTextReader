"""Merging two shared layouts into a new version of one of them, part by part. No Qt/UI code here: it is given each layout's entry in the
list and its file's contents, says what differs in words, and builds the result from the side picked for each part.

"old" is the layout that gets the new version, "new" the one that is merged into it."""
import json
from dataclasses import dataclass, field

from services.hotkeys import hotkey_layout
from services.layouts import layout_catalog_service as catalog

OLD, NEW = "old", "new"
SAME_KEYS = ("name", "description", "areas", "automations", "rules", "filters")


@dataclass
class Part:
    key: str
    title: str
    old_summary: str  # In a few words: "2 areas".
    new_summary: str
    old_lines: list[str]  # Everything in it; a line may end with "(hotkey ...)".
    new_lines: list[str]
    same: bool
    default: str  # OLD or NEW
    old_rows: list["AreaRow"] = field(default_factory=list)  # The areas, for the part that holds them.
    new_rows: list["AreaRow"] = field(default_factory=list)
    headers: list[str] = field(default_factory=list)  # For a part shown as a table: its columns ("Hotkey" only as the last one).
    old_table: list["Row"] = field(default_factory=list)
    new_table: list["Row"] = field(default_factory=list)


@dataclass(frozen=True)
class Row:
    cells: tuple[str, ...]  # The words of the columns before the hotkey.
    hotkey: str | None = None
    wants_hotkey: bool = False  # With no hotkey, it says that none is set.


@dataclass
class AreaRow:
    name: str
    kind: str
    box: str  # "x, y" over "width x height", or "No box".
    hotkey: str | None
    voice: str | None


def _shown_hotkey(layout: dict, hotkey: str) -> str:
    return hotkey_layout.from_shared(hotkey) if layout.get("hotkey_names") == hotkey_layout.MARK else hotkey


def _area_lines(layout: dict) -> list[str]:
    lines = []
    pages = layout.get("pages") or []
    for area in layout.get("areas") or []:
        if not isinstance(area, dict):
            continue
        kind = "Clipboard" if area.get("read_clipboard") else "Read Area" if area.get("area_type") == "read_area" else "Quick Read Area"
        words = [kind]
        region = area.get("region")
        if isinstance(region, list) and len(region) == 4:
            words.append(f"box {region[2]} x {region[3]} at {region[0]}, {region[1]}")
        if area.get("voice"):
            words.append(f"voice {area['voice']}")
        if area.get("translate"):
            words.append("translates")
        page = area.get("page", 0)
        if len(pages) > 1 and isinstance(page, int) and 0 <= page < len(pages):
            words.append(f"on {pages[page]}")
        line = f"{area.get('name', '')}: {', '.join(words)}"
        if area.get("hotkey"):
            line += f" (hotkey {_shown_hotkey(layout, area['hotkey'])})"
        lines.append(line)
    return lines


def _area_rows(layout: dict) -> list[AreaRow]:
    rows = []
    pages = layout.get("pages") or []
    for area in layout.get("areas") or []:
        if not isinstance(area, dict):
            continue
        kind = "Clipboard" if area.get("read_clipboard") else "Read Area" if area.get("area_type") == "read_area" else "Quick Read Area"
        if area.get("translate"):
            kind += ", translates"
        page = area.get("page", 0)
        if len(pages) > 1 and isinstance(page, int) and 0 <= page < len(pages):
            kind += f", {pages[page]}"
        region = area.get("region")
        box = f"{region[0]}, {region[1]}\n{region[2]} x {region[3]}" if isinstance(region, list) and len(region) == 4 else "No box"
        hotkey = _shown_hotkey(layout, area["hotkey"]) if area.get("hotkey") else None
        rows.append(AreaRow(str(area.get("name", "")), kind, box, hotkey, str(area["voice"]) if area.get("voice") else None))
    return rows


def _automation_rows(layout: dict, note: str) -> list[Row]:
    data = layout.get("automations") or {}
    rows = []
    for combo in data.get("area_combos", []):
        steps = ", ".join(str(step.get("target", "")) for step in combo.get("steps", []) if step.get("target"))
        hotkey = _shown_hotkey(layout, combo["hotkey"]) if combo.get("hotkey") else None
        rows.append(Row((str(combo.get("name", "")), "Combo", steps), hotkey, wants_hotkey=True))
    for item in data.get("detection_areas", []):
        rows.append(Row((str(item.get("name", "")), "Detection Area", str(item.get("target") or ""))))
    if data.get("auto_monitor") and data.get("auto_monitor_program"):
        rows.append(Row((str(data["auto_monitor_program"]), "Starts monitoring", "")))
    if note:
        rows.append(Row((note, "Note", "")))
    return rows


def _rule_rows(layout: dict, note: str) -> list[Row]:
    rows = [Row((find, replace)) for find, replace in catalog._text_rules_detail(layout)["replacements"]]
    if rows and not (layout.get("text_replacement") or {}).get("enabled", True):
        rows.insert(0, Row(("All rules", "Turned off")))
    if note:
        rows.append(Row(("Note", note)))
    return rows


def _filter_rows(layout: dict) -> list[Row]:
    detail = catalog._text_rules_detail(layout)
    return [Row((words, "On")) for words in detail["filters"]] + [Row((word, "Ignored word")) for word in detail["ignored_words"]]


def _count(number: int, word: str) -> str:
    return f"{number} {word}{'' if number == 1 else 's'}" if number else "none"


def parts(old_entry: dict, old: dict, new_entry: dict, new: dict) -> list[Part]:
    """Every part that can be picked from either side."""
    found = []

    def add(key: str, title: str, values: tuple, lines: tuple, summaries: tuple, default: str | None = None) -> None:
        if default is None:  # The newer one, unless it has nothing there.
            default = NEW if lines[1] or not lines[0] else OLD
        found.append(Part(key, title, summaries[0], summaries[1], lines[0], lines[1], values[0] == values[1], default))

    pairs = ((old_entry, old), (new_entry, new))
    names = tuple(str(entry.get("name", "")) for entry, _layout in pairs)
    add("name", "Name", names, ([names[0]], [names[1]]), names, default=OLD)
    words = tuple((str(e.get("short_description", "")), str(e.get("description", ""))) for e, _layout in pairs)
    lines = tuple([text for text in (f"Short: {short}" if short else "", long) if text] for short, long in words)
    add("description", "Description", words, lines, tuple(_count(len(long.splitlines()), "line") for _short, long in words))
    values = tuple((layout.get("areas"), layout.get("pages"), layout.get("screen")) for _e, layout in pairs)
    lines = tuple(_area_lines(layout) for _e, layout in pairs)
    add("areas", "Areas and Hotkeys", values, lines, tuple(_count(len(side), "area") for side in lines))
    found[-1].old_rows, found[-1].new_rows = (_area_rows(layout) for _e, layout in pairs)
    values = tuple((layout.get("automations"), str(entry.get("automations_note", ""))) for entry, layout in pairs)
    tables = tuple(_automation_rows(layout, str(entry.get("automations_note", ""))) for entry, layout in pairs)
    counts = tuple(
        len((layout.get("automations") or {}).get("area_combos", [])) + len((layout.get("automations") or {}).get("detection_areas", []))
        for _e, layout in pairs
    )
    add("automations", "Automations", values, tables, tuple(_count(number, "automation") for number in counts))
    found[-1].headers, found[-1].old_table, found[-1].new_table = ["Name", "Kind", "Reads", "Hotkey"], *tables
    values = tuple((layout.get("text_replacement"), str(entry.get("text_rules_note", ""))) for entry, layout in pairs)
    tables = tuple(_rule_rows(layout, str(entry.get("text_rules_note", ""))) for entry, layout in pairs)
    add("rules", "Text Replacement", values, tables,
        tuple(_count(len((layout.get("text_replacement") or {}).get("rules") or []), "rule") for _e, layout in pairs))
    found[-1].headers, found[-1].old_table, found[-1].new_table = ["Find", "Replace With"], *tables
    values = tuple(layout.get("text_filters") for _e, layout in pairs)
    tables = tuple(_filter_rows(layout) for _e, layout in pairs)
    add("filters", "Text Filters", values, tables, tuple(_count(len(side), "setting") for side in tables))
    found[-1].headers, found[-1].old_table, found[-1].new_table = ["Setting", "Value"], *tables
    return found


def merged(old_entry: dict, old: dict, new_entry: dict, new: dict, picks: dict[str, str]) -> tuple[dict, dict]:
    """(the layout, the words about it) with each part from the side picked for it. A part that is not named comes from the new one,
    except the name."""
    entries = {OLD: old_entry, NEW: new_entry}
    layouts = {OLD: old, NEW: new}

    def side(key: str) -> str:
        return picks.get(key, OLD if key == "name" else NEW)

    base = layouts[side("areas")]
    result = json.loads(json.dumps(base))
    for key, part in (("automations", "automations"), ("rules", "text_replacement"), ("filters", "text_filters")):
        source = layouts[side(key)]
        if part not in source:
            result.pop(part, None)
            continue
        value = json.loads(json.dumps(source[part]))
        # Hotkeys must be written the same way all through one file.
        marked, theirs = (layout.get("hotkey_names") == hotkey_layout.MARK for layout in (base, source))
        if part == "automations" and marked != theirs:
            hotkey_layout.convert_layout(value, hotkey_layout.to_shared if marked else hotkey_layout.from_shared)
        result[part] = value
    details = {
        "name": str(entries[side("name")].get("name", "")),
        "description": entries[side("description")].get("description", ""),
        "short_description": entries[side("description")].get("short_description", ""),
        "automations_note": entries[side("automations")].get("automations_note", ""),
        "text_rules_note": entries[side("rules")].get("text_rules_note", ""),
    }
    return result, details


def problems(layout: dict) -> list[str]:
    """What would not work in a merged layout: automations that read an area it does not have."""
    names = {str(area.get("name", "")) for area in layout.get("areas") or [] if isinstance(area, dict)}
    data = layout.get("automations") or {}
    found = []
    for combo in data.get("area_combos", []):
        for step in combo.get("steps", []):
            if step.get("target") and step["target"] not in names:
                found.append(f"The combo \"{combo.get('name', '')}\" reads \"{step['target']}\", which is not among the picked areas.")
    for item in data.get("detection_areas", []):
        if item.get("target") and item["target"] not in names:
            found.append(f"The Detection Area \"{item.get('name', '')}\" reads \"{item['target']}\", which is not among the picked areas.")
    return found

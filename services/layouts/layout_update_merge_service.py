"""Updating a downloaded layout you have changed: what is different between your copy and the other version, one item at a time
(each area, combo, Detection Area, text rule and filter setting), and the layout made from the side picked for each item. No Qt/UI
code here: callers hand this service files and get a plan and a result back.

"mine" is your copy, "new" the version being put in (a newer one, or an older one when going back). The version you downloaded
("baseline", when it can be had) tells what you changed yourself, so those items start on your side and the rest on the new one.
The new version is first fitted to the screen your copy is made for, so a box is only different when it really is."""
import copy
import json
import os
import tempfile
from dataclasses import dataclass, field

from services.layouts import layout_catalog_service as catalog
from services.layouts import layout_library_service, layout_merge_service, layout_service

MINE, NEW, BOTH = "mine", "new", "both"  # BOTH: your changes on top of the new version, field by field.

AREAS, COMBOS, DETECTIONS, RULES, FILTERS = "areas", "combos", "detections", "rules", "filters"
GROUP_TITLES = {
    AREAS: "Read Areas and Hotkeys", COMBOS: "Combos", DETECTIONS: "Detection Areas", RULES: "Text Replacement", FILTERS: "Text Filters",
}

# What a changed setting is called in the words under an item.
_FIELD_WORDS = {
    "name": "name", "region": "box", "hotkey": "hotkey", "voice": "voice", "speed": "speed", "volume": "volume", "translate": "translation",
    "translate_to": "translation", "translate_hint": "translation", "ocr_engine": "OCR engine", "area_type": "kind", "page": "tab",
    "steps": "steps", "target": "area it reads", "find": "find", "replace": "replace with", "match_case": "match case", "regex": "pattern",
    "enabled": "on or off", "picture": "picture", "tolerance": "match", "trigger_text": "text to look for",
}
_FILTER_WORDS = {
    "ignored_words": "Words never read", "char_normalization": "Fix OCR mix-ups", "letters_only": "Letters only", "letters_keep": "Letters to keep",
    "ignore_usernames": "Skip chat names", "ignore_already_read": "Skip text already read", "ignore_gibberish": "Skip gibberish",
    "unit_detection": "Read units in full",
}


@dataclass
class Item:
    group: str
    key: str  # What tells an item from the others in its group (the name of an area, the find words of a rule...).
    title: str
    state: str  # "both" (in both, and different), "only_new" or "only_mine".
    mine: object  # The piece of the layout file, or None when your copy does not have it.
    new: object
    mine_words: str
    new_words: str
    mine_hotkey: str | None = None
    new_hotkey: str | None = None
    wants_hotkey: bool = False  # With no hotkey, it says that none is set.
    changed: str = ""  # For an item in both: what is different, in words.
    by_you: bool = False  # You changed (added, or took away) it since you downloaded.
    default: str = NEW  # The side that starts picked: MINE, NEW or BOTH (an item only on one side: the side that has it means "include").
    renamed: str = ""  # You gave it another name: the one it has in the version you downloaded.
    combined: object = None  # For BOTH: what the new version's changes and yours make together (None: it can't be offered).
    combined_words: str = ""
    combined_hotkey: str | None = None
    combined_page_from: str = NEW  # Which layout's tab list the "page" of a combined area counts in.


@dataclass
class Plan:
    name: str
    old_version: int
    new_version: int
    mine: dict
    new: dict
    baseline: dict | None  # The version you downloaded, as it fits your screen. None when it could not be had.
    items: list[Item] = field(default_factory=list)
    same: dict[str, int] = field(default_factory=dict)  # How many items of each group are the same in both (not listed).
    renames: dict[str, dict[str, str]] = field(default_factory=dict)  # Per group: the name in the version you downloaded -> the name you gave.

    @property
    def needs_choice(self) -> bool:
        """Whether there is something of yours to decide about. Without the downloaded version nothing is known about what you changed, so
        any difference is something to look at."""
        if self.baseline is None:
            return bool(self.items)
        return any(item.by_you for item in self.items)


# -- reading the files ------------------------------------------------------------------------------------------------


def _load(path: str, screen: tuple[int, int] | None) -> dict:
    """A layout file as a dict, hotkeys written as this keyboard calls them, and (with `screen`) the boxes fitted to a screen of that size."""
    snapshot, report = layout_service.load_layout(path)
    if report is not None:
        raise ValueError("This layout is from the previous version. Convert it first.")
    if screen is not None and layout_service.screen_size(snapshot) not in (None, screen):
        layout_service.scale_to_screen(snapshot, screen, layout_service.FIT_STRETCH)
    return layout_service.layout_to_dict(snapshot)


def make_plan(mine_path: str, new_path: str, baseline_path: str | None, name: str, old_version: int, new_version: int) -> Plan:
    """What is different between the layout at `mine_path` and the one at `new_path` (the version downloaded is at `baseline_path`)."""
    mine = _load(mine_path, None)
    screen = (int(mine["screen"]["width"]), int(mine["screen"]["height"])) if isinstance(mine.get("screen"), dict) and mine["screen"].get("width") else None
    new = _load(new_path, screen)
    baseline = None
    if baseline_path:
        try:
            baseline = _load(baseline_path, screen)
        except (OSError, ValueError, KeyError):
            baseline = None
    plan = Plan(name, old_version, new_version, mine, new, baseline)
    for group in (AREAS, COMBOS, DETECTIONS, RULES, FILTERS):
        plan.renames[group] = _find_renames(plan, group)
        _fill_group(plan, group)
    return plan


# -- the items of each group --------------------------------------------------------------------------------------------


def _pieces(layout: dict | None, group: str) -> dict[str, object]:
    """The items of one group of a layout, by their key."""
    if not layout:
        return {}
    automations = layout.get("automations") or {}
    if group == AREAS:
        return {str(item.get("name", "")): item for item in layout.get("areas") or [] if isinstance(item, dict)}
    if group == COMBOS:
        return {str(item.get("name", "")): item for item in automations.get("area_combos") or [] if isinstance(item, dict)}
    if group == DETECTIONS:
        return {str(item.get("name", "")): item for item in automations.get("detection_areas") or [] if isinstance(item, dict)}
    if group == RULES:
        rules = (layout.get("text_replacement") or {}).get("rules") or []
        found: dict[str, object] = {}
        for item in rules:
            if not isinstance(item, dict):
                continue
            key, number = _rule_key(item), 1
            while key in found:  # Two rules that find the same text are kept both: the second one gets its own key.
                number += 1
                key = f"{_rule_key(item)}\u0002{number}"
            found[key] = item
        return found
    return dict(layout.get("text_filters") or {})


def _rule_key(rule: dict) -> str:
    return f"{rule.get('find', '')}\u0001{rule.get('change', '')}"


def _title(group: str, key: str, piece) -> str:
    if group == RULES:
        return str(piece.get("find") or "(any text)") if isinstance(piece, dict) else key.split("\u0001")[0]
    if group == FILTERS:
        return _FILTER_WORDS.get(key, key)
    return key or "(no name)"


def _words(group: str, piece, layout: dict) -> str:
    """The item in a few words."""
    if piece is None:
        return ""
    if group == AREAS:
        kind = "Clipboard" if piece.get("read_clipboard") else "Read Area" if piece.get("area_type") == "read_area" else "Quick Read Area"
        words = [kind]
        region = piece.get("region")
        if isinstance(region, list) and len(region) == 4:
            words.append(f"box {region[2]} x {region[3]} at {region[0]}, {region[1]}")
        if piece.get("voice"):
            words.append(f"voice {piece['voice']}")
        if piece.get("translate"):
            words.append("translates")
        pages = layout.get("pages") or []
        page = piece.get("page", 0)
        if len(pages) > 1 and isinstance(page, int) and 0 <= page < len(pages):
            words.append(f"in {pages[page]}")
        return ", ".join(words)
    if group == COMBOS:
        steps = ", ".join(str(step.get("target", "")) for step in piece.get("steps", []) if isinstance(step, dict) and step.get("target"))
        return f"Reads {steps}" if steps else "No steps"
    if group == DETECTIONS:
        return f"Reads {piece['target']}" if piece.get("target") else "Watches a spot"
    if group == RULES:
        if piece.get("change"):
            return f"Changes rule on \"{piece.get('find', '')}\""
        return f"\"{piece.get('find', '')}\" becomes \"{piece.get('replace', '')}\""
    if isinstance(piece, bool):
        return "On" if piece else "Off"
    return str(piece) if str(piece) else "Empty"


def _hotkey_of(group: str, piece) -> str | None:
    return str(piece["hotkey"]) if group in (AREAS, COMBOS) and isinstance(piece, dict) and piece.get("hotkey") else None


def _what_changed(group: str, mine, new) -> str:
    if group == FILTERS or not isinstance(mine, dict) or not isinstance(new, dict):
        return ""
    names = []
    for key in sorted(set(mine) | set(new)):
        if mine.get(key) != new.get(key):
            word = _FIELD_WORDS.get(key, "settings")
            if word not in names:
                names.append(word)
    return ", ".join(names)


def _similar(a: dict, b: dict) -> float:
    """How much of `a` (apart from its name) is in `b` the same."""
    keys = [key for key in a if key != "name"]
    return sum(1 for key in keys if a.get(key) == b.get(key)) / len(keys) if keys else 0.0


def _find_renames(plan: Plan, group: str) -> dict[str, str]:
    """Areas, combos and Detection Areas you gave another name: one that was in the version you downloaded and is in the new one, but not
    in yours, next to one of yours that is new and is the same but for the name."""
    if plan.baseline is None or group not in (AREAS, COMBOS, DETECTIONS):
        return {}
    mine, new, base = _pieces(plan.mine, group), _pieces(plan.new, group), _pieces(plan.baseline, group)
    fresh = [key for key in mine if key not in base and key not in new]
    found: dict[str, str] = {}
    for old in (key for key in base if key not in mine and key in new):
        best, score = "", 0.0
        for other in fresh:
            if other in found.values():
                continue
            likeness = _similar(base[old], mine[other])
            if likeness > score:
                best, score = other, likeness
        if best and score >= 0.6:
            found[old] = best
    return found


def _mine_pieces(plan: Plan, group: str) -> dict[str, object]:
    """Your items by key, an item you renamed under the name it had in the version you downloaded (so it lines up with the new one's)."""
    pieces = _pieces(plan.mine, group)
    for old, own in plan.renames.get(group, {}).items():
        if own in pieces:
            pieces[old] = pieces.pop(own)
    return pieces


def _three_way(base: dict, mine: dict, new: dict) -> dict:
    """The new version's changes with yours on top: a setting you changed is yours, any other is the new version's."""
    result = {}
    for key in [*new, *(key for key in mine if key not in new)]:
        yours_changed = key in mine and mine.get(key) != base.get(key) or key not in mine and key in base
        source = mine if yours_changed else new
        if key in source:
            result[key] = copy.deepcopy(source[key])
    return result


def _fill_group(plan: Plan, group: str) -> None:
    mine, new = _mine_pieces(plan, group), _pieces(plan.new, group)
    base = _pieces(plan.baseline, group) if plan.baseline is not None else None
    same = 0
    keys = [*new, *(key for key in mine if key not in new)]
    for key in keys:
        in_mine, in_new = key in mine, key in new
        if in_mine and in_new and mine[key] == new[key]:
            same += 1
            continue
        item = Item(
            group, key, _title(group, key, mine.get(key, new.get(key))),
            "both" if in_mine and in_new else "only_new" if in_new else "only_mine",
            mine.get(key), new.get(key), _words(group, mine.get(key), plan.mine), _words(group, new.get(key), plan.new),
            _hotkey_of(group, mine.get(key)), _hotkey_of(group, new.get(key)), wants_hotkey=group in (AREAS, COMBOS),
            changed=_what_changed(group, mine.get(key), new.get(key)),
        )
        if key in plan.renames.get(group, {}):
            item.renamed = key
            item.title = str(item.mine.get("name") or key)  # Under the name you gave it.
        if base is not None:
            if item.state == "both":
                item.by_you = mine[key] != base.get(key)
            elif item.state == "only_mine":
                item.by_you = key not in base  # You added it. (Not in the new one because the maker took it away: not yours.)
            else:
                item.by_you = key in base  # It was there when you downloaded, and you took it away.
        # Where it starts: your own changes stay, the rest follow the new version.
        if item.state == "both" and base is not None and key in base and isinstance(mine[key], dict) and group != FILTERS:
            item.combined = _three_way(base[key], mine[key], new[key])
            item.combined_words = _words(group, item.combined, plan.new)
            item.combined_hotkey = _hotkey_of(group, item.combined)
            if group == AREAS and item.combined.get("page") == mine[key].get("page") != new[key].get("page"):
                item.combined_page_from = MINE
            if item.combined == item.mine or item.combined == item.new:
                item.combined = None  # The same as one of the two: nothing more to offer.
        if item.state == "both":
            if not item.by_you:
                item.default = NEW
            else:
                item.default = BOTH if item.combined is not None else MINE
        elif item.state == "only_mine":
            item.default = MINE if base is None or item.by_you else NEW  # NEW: left out, the maker took it away.
        else:
            item.default = NEW if base is None or not item.by_you else MINE  # MINE: left out, you took it away.
        plan.items.append(item)
    plan.same[group] = same


# -- the result -------------------------------------------------------------------------------------------------------------


def _chosen(plan: Plan, group: str, picks: dict[tuple[str, str], str]) -> list[Item]:
    """The items of a group that end up in the layout (listed ones by the pick, the same ones from the new version), in the new
    version's order and yours after."""
    mine, new = _mine_pieces(plan, group), _pieces(plan.new, group)
    listed = {item.key: item for item in plan.items if item.group == group}
    found = []
    for key in [*new, *(key for key in mine if key not in new)]:
        item = listed.get(key)
        side = picks.get((group, key), item.default) if item is not None else NEW
        found.append((key, side if item is not None else NEW, item))
    return found


def _side_piece(item: Item, side: str) -> tuple[object, bool] | None:
    """The piece an item gives for a pick, and whether its tab numbers are yours: None when that side does not have it."""
    if side == BOTH and item.combined is not None:
        return item.combined, item.combined_page_from == MINE
    piece = item.new if side == NEW else item.mine
    return (piece, side != NEW) if piece is not None else None


def merged(plan: Plan, picks: dict[tuple[str, str], str]) -> dict:
    """The layout (a dict like layout_service.layout_to_dict gives) made from the picks: {(group, key): MINE, NEW or BOTH} for the items listed
    in the plan. An item with no pick starts on its default."""
    result = copy.deepcopy(plan.new)
    automations = result.setdefault("automations", {}) if (plan.new.get("automations") is not None or plan.mine.get("automations") is not None) else None

    # Read Areas: the tabs of the new version, and a tab of yours that it does not have is added.
    pages = list(result.get("pages") or ["Tab 1"])
    areas = []
    for key, side, item in _chosen(plan, AREAS, picks):
        if item is None:
            piece = copy.deepcopy(_pieces(plan.new, AREAS)[key])
        else:
            found = _side_piece(item, side)
            if found is None:
                continue  # The side picked does not have it: it is left out.
            piece, from_mine = copy.deepcopy(found[0]), found[1]
            if from_mine:
                own_pages = plan.mine.get("pages") or []
                number = piece.get("page", 0)
                name = own_pages[number] if isinstance(number, int) and 0 <= number < len(own_pages) else (pages[0] if pages else "Tab 1")
                if name not in pages:
                    pages.append(name)
                piece["page"] = pages.index(name)
        areas.append(piece)
    result["areas"], result["pages"] = areas, pages

    for group, name in ((COMBOS, "area_combos"), (DETECTIONS, "detection_areas")):
        if automations is None:
            continue
        pieces = []
        for key, side, item in _chosen(plan, group, picks):
            piece = _pieces(plan.new, group).get(key) if item is None else (_side_piece(item, side) or (None,))[0]
            if piece is not None:
                pieces.append(copy.deepcopy(piece))
        automations[name] = pieces

    # An area you renamed keeps your name: what reads it by its old name now reads it by yours.
    names = {str(area.get("name", "")) for area in areas}
    for old, own in plan.renames.get(AREAS, {}).items():
        if own in names and old not in names and automations is not None:
            for piece in [*(automations.get("area_combos") or []), *(automations.get("detection_areas") or [])]:
                if piece.get("target") == old:
                    piece["target"] = own
                for step in piece.get("steps") or []:
                    if isinstance(step, dict) and step.get("target") == old:
                        step["target"] = own

    # Your own choice of a program to start monitoring with stays when you changed it.
    if automations is not None and plan.baseline is not None:
        for setting in ("auto_monitor", "auto_monitor_program"):
            own = (plan.mine.get("automations") or {}).get(setting)
            if own != (plan.baseline.get("automations") or {}).get(setting):
                automations[setting] = own

    rules = []
    for key, side, item in _chosen(plan, RULES, picks):
        piece = _pieces(plan.new, RULES).get(key) if item is None else (_side_piece(item, side) or (None,))[0]
        if piece is not None:
            rules.append(copy.deepcopy(piece))
    if rules or plan.mine.get("text_replacement") or plan.new.get("text_replacement"):
        replacement = result.get("text_replacement") if isinstance(result.get("text_replacement"), dict) else {}
        replacement["rules"] = rules
        own_on = (plan.mine.get("text_replacement") or {}).get("enabled", True)
        if plan.baseline is not None and own_on != (plan.baseline.get("text_replacement") or {}).get("enabled", True):
            replacement["enabled"] = own_on
        replacement.setdefault("enabled", True)
        result["text_replacement"] = replacement

    filters = dict(result.get("text_filters") or {})
    for item in plan.items:
        if item.group != FILTERS:
            continue
        if picks.get((FILTERS, item.key), item.default) in (MINE, BOTH):
            if item.mine is None:
                filters.pop(item.key, None)
            else:
                filters[item.key] = copy.deepcopy(item.mine)
    if filters or plan.new.get("text_filters") is not None:
        result["text_filters"] = filters
    return result


def problems(plan: Plan, picks: dict[tuple[str, str], str]) -> list[str]:
    """What would not work with these picks: an automation that reads an area the result does not have."""
    return layout_merge_service.problems(merged(plan, picks))


@dataclass
class PendingMerge:
    """A merge that was picked and is open in the program, waiting for the person to save it."""
    plan: Plan
    picks: dict[tuple[str, str], str]
    path: str  # The layout file it will be saved into.
    entry: "catalog.CatalogEntry"
    version: int

    def layout(self) -> dict:
        return merged(self.plan, self.picks)


def finish(pending: PendingMerge) -> None:
    """The merged layout was saved into its file: notes it is the shared layout's version now, and whether it holds changes of the person's."""
    catalog.remember_download_keeping(pending.path, pending.entry, pending.version)
    if pending.layout() == pending.plan.new:
        catalog.note_untouched(pending.path)  # Nothing of yours is in it: it is the new version as it is.
    else:
        catalog.note_edited(pending.path)
    layout_library_service.discard_original(pending.path)  # The copy kept from before fitting does not fit this file any more.


# -- the whole job, for a button -------------------------------------------------------------------------------------------


def will_merge(path: str, entry: "catalog.CatalogEntry | None" = None) -> bool:
    """Whether updating the layout at `path` may ask what to keep, which is when you changed it (the buttons then say Merge)."""
    return catalog.edited_since_download(path, entry) is True


def prepare(path: str, entry: "catalog.CatalogEntry", have: int, version: int | None = None) -> Plan | None:
    """Gets the version to put in (the newest unless `version` says) and the one downloaded, and says what is different. None: nothing of
    yours to decide about, so the file can just be replaced. Needs the internet; raises OSError."""
    target = version or entry.version
    if catalog.edited_since_download(path, entry) is False:
        return None  # You never changed it.
    with tempfile.TemporaryDirectory() as folder:
        new_path = catalog.download(entry, os.path.join(folder, "new.json"), version=target)
        base_path = None
        try:
            base_path = catalog.download(entry, os.path.join(folder, "base.json"), version=have)
        except OSError:
            base_path = None  # Not kept any more: nothing is known about what you changed.
        try:
            plan = make_plan(path, new_path, base_path, str((catalog.origin_of(path) or {}).get("name") or entry.name), have, target)
        except (ValueError, KeyError, json.JSONDecodeError) as error:
            raise OSError(f"Couldn't compare the layouts: {error}") from error
    return plan if plan.needs_choice else None

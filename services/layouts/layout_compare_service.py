"""What changed between two versions of a layout, part by part (the Read Areas, the automations, the Text Rules and so on), for the window
that shows it. No Qt/UI code here: it is given the two layouts (as they are in their files) and gives back plain data."""
from dataclasses import dataclass, field

from services.layouts import layout_catalog_service as catalog


@dataclass
class Line:
    text: str
    mark: str = ""  # "" (the same in both), "added" (only in the new one) or "removed" (only in the old one).


@dataclass
class Section:
    title: str
    status: str  # "Same", "Updated", "New" (the old one had none) or "Removed" (the new one has none).
    old: list[Line] = field(default_factory=list)
    new: list[Line] = field(default_factory=list)


@dataclass
class Comparison:
    old_version: int
    new_version: int
    sections: list[Section]

    def changed(self) -> list[Section]:
        return [section for section in self.sections if section.status != "Same"]

    def same(self) -> list[Section]:
        return [section for section in self.sections if section.status == "Same"]


def _parts(layout: dict) -> list[tuple[str, list[str]]]:
    """The parts of a layout that are compared, each as lines of words."""
    summary = catalog.summarize(layout)
    detail = summary["text_rules_detail"]
    rules = list(summary["text_rules"])
    rules += [f"{find}  →  {replace}" for find, replace in detail["replacements"]]
    rules += [f"Ignored word: {word}" for word in detail["ignored_words"]]
    screen = summary["screen"]
    return [
        ("Read Areas", [
            f"{area['name']}: {area['kind']}, {str(area['hotkey']).upper() if area['hotkey'] else 'no hotkey'}" for area in summary["areas"]
        ]),
        ("Automations", list(summary["automations"])),
        ("Text Rules", rules),
        ("Translation", list(summary["translations"])),
        ("Add-ons", [name for _id, name in summary["addons"]]),
        ("Screen", [f"{screen['width']} x {screen['height']}"] if isinstance(screen, dict) and screen.get("width") else []),
    ]


def compare(old: dict, new: dict, old_version: int, new_version: int) -> Comparison:
    """The old layout and the new one, part by part. A line only the old one has is marked removed (in the old column), a line only the
    new one has is marked added (in the new column)."""
    sections = []
    for (title, before), (_title, after) in zip(_parts(old), _parts(new)):
        removed, added = set(before) - set(after), set(after) - set(before)
        old_lines = [Line(text, "removed" if text in removed else "") for text in before]
        new_lines = [Line(text, "added" if text in added else "") for text in after]
        if before == after:
            status = "Same"
        elif not before:
            status = "New"
        elif not after:
            status = "Removed"
        else:
            status = "Updated"
        sections.append(Section(title, status, old_lines, new_lines))
    return Comparison(old_version, new_version, sections)

"""What can be left out of a layout before it is shared (the Text Replacement rules, a combo, the voices...). No Qt/UI code here:
the Submit window and the reviewer give a LeaveOut and a layout, and get a copy of the layout without those parts."""
import json
from dataclasses import dataclass, field


@dataclass
class LeaveOut:
    """What the reviewer takes out of a layout before it is shared (a layout is shared as it is, minus these)."""

    text_replacement: bool = False  # The Text Replacement rules.
    text_filters: bool = False  # The Text Filters, with the ignored words.
    combos: set[str] = field(default_factory=set)  # Combos, by name.
    detections: set[str] = field(default_factory=set)  # Detection Areas, by name (with their pictures).
    auto_monitor: bool = False  # Starting to watch when a program starts (the program's name).
    translation: bool = False  # Which areas translate, and the languages.
    addons: bool = False  # The add-ons the areas use (Piper and Kokoro voices, OCR engines, translation): each area uses what the person has.
    voices: bool = False  # The voice of each area (so each uses the voice the person has).
    areas: set[str] = field(default_factory=set)  # Areas, by name.

    def to_dict(self) -> dict:
        """For a draft: what is left out, as plain data."""
        return {
            "text_replacement": self.text_replacement, "text_filters": self.text_filters, "combos": sorted(self.combos),
            "detections": sorted(self.detections), "auto_monitor": self.auto_monitor, "translation": self.translation,
            "addons": self.addons, "voices": self.voices, "areas": sorted(self.areas),
        }

    @staticmethod
    def from_dict(data: dict) -> "LeaveOut":
        """What to_dict wrote (anything missing or odd is left in)."""
        data = data if isinstance(data, dict) else {}
        return LeaveOut(
            text_replacement=bool(data.get("text_replacement")), text_filters=bool(data.get("text_filters")),
            combos={str(x) for x in data.get("combos") or []}, detections={str(x) for x in data.get("detections") or []},
            auto_monitor=bool(data.get("auto_monitor")), translation=bool(data.get("translation")), addons=bool(data.get("addons")),
            voices=bool(data.get("voices")), areas={str(x) for x in data.get("areas") or []},
        )

    def any(self) -> bool:
        return any((self.text_replacement, self.text_filters, self.combos, self.detections, self.auto_monitor, self.translation, self.addons, self.voices, self.areas))

    def words(self) -> list[str]:
        """What is left out, in words."""
        names = (
            (self.text_replacement, "the Text Replacement rules"), (self.text_filters, "the Text Filters"),
            (self.auto_monitor, "starting with a program"), (self.translation, "translation"), (self.addons, "the add-ons"), (self.voices, "the voices"),
        )
        found = [text for on, text in names if on]
        for count, one, many in ((len(self.combos), "combo", "combos"), (len(self.detections), "Detection Area", "Detection Areas"),
                                 (len(self.areas), "area", "areas")):
            if count:
                found.append(f"{count} {one if count == 1 else many}")
        return found


def leave_out(layout: dict, leave: LeaveOut) -> dict:
    """A copy of a layout without what is left out. Taking an area out also takes it out of the combos that read it, and a Detection
    Area that read it reads nothing. The layout that was given is not changed."""
    result = json.loads(json.dumps(layout))
    if leave.text_replacement:
        result.pop("text_replacement", None)
    if leave.text_filters:
        result.pop("text_filters", None)
    automations = result.get("automations")
    if isinstance(automations, dict):
        automations["area_combos"] = [combo for combo in automations.get("area_combos", []) if combo.get("name") not in leave.combos]
        automations["detection_areas"] = [
            item for item in automations.get("detection_areas", []) if item.get("name") not in leave.detections
        ]
        if leave.auto_monitor:
            automations["auto_monitor"] = False
            automations["auto_monitor_program"] = ""
    areas = [area for area in result.get("areas", []) if isinstance(area, dict)]
    if leave.areas:
        areas = [area for area in areas if area.get("name") not in leave.areas]
        result["areas"] = areas
        if isinstance(automations, dict):
            for combo in automations.get("area_combos", []):
                combo["steps"] = [step for step in combo.get("steps", []) if step.get("target") not in leave.areas]
            for detection in automations.get("detection_areas", []):
                if detection.get("target") in leave.areas:
                    detection["target"] = ""
    for area in areas:
        if leave.translation:
            area["translate"] = False
            area["translate_from"] = area["translate_to"] = area["translate_hint"] = ""
        if leave.addons:
            if str(area.get("voice") or "").startswith(("Piper", "Kokoro")):
                area["voice"] = None
            area["ocr_engine"] = ""
            area["translate"] = False
            area["translate_from"] = area["translate_to"] = area["translate_hint"] = ""
        if leave.voices:
            area["voice"] = None
    return result

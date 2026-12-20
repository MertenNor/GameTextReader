"""Saved image processing presets: named sets of the Image Processing settings, kept in the data folder so any
area can use them. No Qt/UI code here: callers list, save and delete presets by name."""
import json
import os
from dataclasses import asdict, fields

from constants import APP_DOCUMENTS_DIR
from services.ocr.image_processing_service import ImageProcessingSettings

PRESETS_PATH = os.path.join(APP_DOCUMENTS_DIR, "image_presets.json")


def _settings_from_dict(data: dict) -> ImageProcessingSettings:
    known = {field.name for field in fields(ImageProcessingSettings)}
    return ImageProcessingSettings(**{key: value for key, value in data.items() if key in known})


def load() -> dict[str, ImageProcessingSettings]:
    """The presets by name, in the order they were saved."""
    try:
        with open(PRESETS_PATH, encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, ValueError):
        return {}
    presets = {}
    for name, values in (data.items() if isinstance(data, dict) else []):
        try:
            presets[str(name)] = _settings_from_dict(values)
        except (TypeError, ValueError):
            continue
    return presets


def _write(presets: dict[str, ImageProcessingSettings]) -> None:
    os.makedirs(os.path.dirname(PRESETS_PATH), exist_ok=True)
    with open(PRESETS_PATH, "w", encoding="utf-8") as handle:
        json.dump({name: asdict(settings) for name, settings in presets.items()}, handle, indent=2)


def save(name: str, settings: ImageProcessingSettings) -> None:
    """Keeps the settings under the name, replacing a preset that has it. Raises OSError."""
    presets = load()
    presets[name] = settings
    _write(presets)


def delete(name: str) -> None:
    presets = load()
    if presets.pop(name, None) is not None:
        _write(presets)

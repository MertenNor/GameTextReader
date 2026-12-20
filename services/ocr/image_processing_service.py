"""Image preprocessing applied to a captured area before OCR. No Qt/UI code
here: callers hand this service a PIL image and an ImageProcessingSettings,
and get back a processed PIL image.
"""
from dataclasses import dataclass, field

import numpy as np
from PIL import Image, ImageEnhance


@dataclass
class ImageProcessingSettings:
    brightness: float = 1.0
    contrast: float = 1.0
    saturation: float = 1.0
    sharpness: float = 1.0
    exposure: float = 1.0
    hue: float = 0.0
    threshold: int = 128
    threshold_enabled: bool = False

    color_mask_enabled: bool = False
    # Colors to match, as "#RRGGBB". Empty means nothing is matched yet, so
    # the mask leaves the image untouched until a color is picked.
    color_mask_colors: list[str] = field(default_factory=list)
    color_mask_tolerance: int = 15
    # Fill color for the pixels the mask replaces, as "#RRGGBB". Older
    # layouts stored "black" or "white" here, which still work.
    color_mask_background: str = "#000000"
    color_mask_position: str = "after"  # "before" or "after" the other adjustments
    # Remove pixels close to any of the colors instead of keeping only them.
    color_mask_invert: bool = False


def process_image(image: Image.Image, settings: ImageProcessingSettings) -> Image.Image:
    """Apply the adjustments and, optionally, the color mask.

    The order is: brightness, contrast,
    saturation, sharpness, threshold, hue, exposure (exposure is a second
    brightness pass applied after the hue shift), with the color mask
    applied either before all of that or after all of that depending on
    settings.color_mask_position.
    """
    result = image.convert("RGB")

    if settings.color_mask_enabled and settings.color_mask_position == "before":
        result = _apply_color_mask(result, settings)

    result = _apply_adjustments(result, settings)

    if settings.color_mask_enabled and settings.color_mask_position == "after":
        result = _apply_color_mask(result, settings)

    return result


def mask_input_image(image: Image.Image, settings: ImageProcessingSettings) -> Image.Image:
    """The image exactly as the color mask sees it: the raw image when the
    mask runs first, or the adjusted image when it runs after. Picking a
    mask color from this image guarantees the picked color is one the mask
    can actually match."""
    result = image.convert("RGB")
    if settings.color_mask_position == "after":
        result = _apply_adjustments(result, settings)
    return result


def _apply_adjustments(result: Image.Image, settings: ImageProcessingSettings) -> Image.Image:
    if settings.brightness != 1.0:
        result = ImageEnhance.Brightness(result).enhance(settings.brightness)
    if settings.contrast != 1.0:
        result = ImageEnhance.Contrast(result).enhance(settings.contrast)
    if settings.saturation != 1.0:
        result = ImageEnhance.Color(result).enhance(settings.saturation)
    if settings.sharpness != 1.0:
        result = ImageEnhance.Sharpness(result).enhance(settings.sharpness)
    if settings.threshold_enabled:
        result = _apply_threshold(result, settings.threshold)
    if settings.hue != 0.0:
        result = _shift_hue(result, settings.hue)
    if settings.exposure != 1.0:
        result = ImageEnhance.Brightness(result).enhance(settings.exposure)
    return result


def _shift_hue(image: Image.Image, hue: float) -> Image.Image:
    h, s, v = image.convert("HSV").split()
    shift = int(hue * 255)
    h = h.point(lambda p: (p + shift) % 256)
    return Image.merge("HSV", (h, s, v)).convert("RGB")


def _apply_threshold(image: Image.Image, threshold: int) -> Image.Image:
    # Converted to grayscale first so the cutoff is against luminance, not a
    # single raw channel value.
    grayscale = image.convert("L")
    return grayscale.point(lambda p: 255 if p > threshold else 0).convert("RGB")


def _apply_color_mask(image: Image.Image, settings: ImageProcessingSettings) -> Image.Image:
    """Keep only pixels close to any of color_mask_colors (within
    color_mask_tolerance), replacing everything else with the fill color -
    useful for isolating a game's text color from a busy background before
    OCR. With color_mask_invert, the reverse: pixels close to any of the
    colors are replaced and everything else is kept, e.g. to blank out a
    solid backdrop behind text whose own color varies."""
    if not settings.color_mask_colors:
        return image

    pixels = np.asarray(image.convert("RGB")).astype(np.int32)

    mask = np.zeros(pixels.shape[:2], dtype=bool)
    for color in settings.color_mask_colors:
        distances_squared = np.sum((pixels - np.array(_hex_to_rgb(color))) ** 2, axis=2)
        mask |= distances_squared <= settings.color_mask_tolerance**2
    if settings.color_mask_invert:
        mask = ~mask

    result = pixels.astype(np.uint8).copy()
    result[~mask] = _hex_to_rgb(fill_color_hex(settings.color_mask_background))
    return Image.fromarray(result)


def fill_color_hex(value: str) -> str:
    """Normalize a stored color_mask_background to "#RRGGBB", mapping the
    legacy "black"/"white" names."""
    legacy = {"black": "#000000", "white": "#FFFFFF"}
    return legacy.get(value.lower(), value.upper())


def _hex_to_rgb(hex_color: str) -> tuple[int, int, int]:
    value = hex_color.lstrip("#")
    return (int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16))

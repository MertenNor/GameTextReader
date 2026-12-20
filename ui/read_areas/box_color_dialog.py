"""The box colors: the set new areas take their colors from, and the color picker shared by the Read Areas editor
and an area's Settings panel (the standard Qt color picker, which has a hex field built in)."""
from PySide6.QtGui import QColor
from PySide6.QtWidgets import QColorDialog, QWidget

# Colors people with the usual kinds of color blindness can still tell apart (the Okabe-Ito set), far apart in
# both hue and lightness, so two boxes never look alike. No gray (and none of black and white): with the Transparency
# slider low a gray box is almost see-through, and looks like there is no box at all.
PRESET_COLORS = [
    "#E69F00", "#56B4E9", "#009E73", "#F0E442",
    "#0072B2", "#D55E00", "#CC79A7",
]
# A color needs at least this much color (saturation, 0 to 255) to be given to a new box: darker and lighter versions of
# the set stay clearly colored, never washed out to gray.
MIN_SATURATION = 90
_next_color = 0


def random_box_color() -> str:
    """The next color for a new area's box, as "#RRGGBB": the set above in turn, so neighbours differ the most.
    After the whole set has been used, the same colors come again darker, then lighter."""
    global _next_color
    while True:
        base = QColor(PRESET_COLORS[_next_color % len(PRESET_COLORS)])
        lap = (_next_color // len(PRESET_COLORS)) % 3
        _next_color += 1
        if lap == 1:
            base = base.darker(150)
        elif lap == 2:
            base = base.lighter(150)
        if base.hsvSaturation() >= MIN_SATURATION:
            return base.name().upper()


def choose_box_color(initial: QColor, parent: QWidget | None = None) -> QColor | None:
    """Asks for a box color with the standard color picker (it has a hex field). None if cancelled."""
    color = QColorDialog.getColor(QColor(initial), parent, "Change Box Color")
    return color if color.isValid() else None

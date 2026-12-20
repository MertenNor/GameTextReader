"""The button that shows a hotkey and takes a new one, and the words used to write a hotkey down."""
import weakref

from PySide6.QtCore import QObject, QRectF, QSize, Qt, Signal
from PySide6.QtGui import QColor, QFont, QFontMetrics, QPainter
from PySide6.QtWidgets import QPushButton, QStyle, QStyleOptionButton, QStylePainter, QWidget

from services.hotkeys import gamepad_service, hotkey_layout
from services.hotkeys.hotkey_service import HotkeyService, alternatives

DEFAULT_HOTKEY_LABEL = "Set Hotkey"
CAPTURING_LABEL = "Listening..."

# A hotkey is drawn as small key caps, plain like the button they sit in: room left and right of a key's name
# inside its cap, and around the "+" between caps.
CAP_PADDING = 6
CAP_GAP = 4
# Between two hotkeys that start the same thing.
DIVIDER = "│"
CAP_FACE_COLOR = QColor("#fafafa")
CAP_HELD_COLOR = QColor("#cdd9e6")
CAP_BORDER_COLOR = QColor("#9b9b9b")
CAP_HELD_BORDER_COLOR = QColor("#5f7690")


def split_hotkey(hotkey: str) -> list[str]:
    """The keys of a hotkey like "ctrl+num +": split at each "+" that joins keys, not the one that is a key."""
    return [part.replace("num PLUS", "num +") for part in hotkey.replace("num +", "num PLUS").split("+")]


# The face buttons of a controller are drawn as colored circles: (color, what is on them, its text color).
FACE_STYLES = {
    gamepad_service.XBOX: {
        "south": ("#43a047", "A", "#ffffff"), "east": ("#e53935", "B", "#ffffff"),
        "west": ("#1e88e5", "X", "#ffffff"), "north": ("#f9a825", "Y", "#000000"),
    },
    gamepad_service.PLAYSTATION: {
        "south": ("#4f7fe0", "\u2715", "#ffffff"), "east": ("#e0524f", "\u25cb", "#ffffff"),
        "west": ("#d46aa8", "\u25a1", "#ffffff"), "north": ("#3aa57a", "\u25b3", "#ffffff"),
    },
}


def _format_key_part(part: str) -> str:
    if gamepad_service.is_pad_hotkey(part):
        return gamepad_service.service.name(part.removeprefix(gamepad_service.PREFIX))
    if part.startswith("num "):
        return f"NUMPAD {part.removeprefix('num ').upper()}"
    return hotkey_layout.shown_name(part) or part.upper()


# How the mouse buttons beyond left and right are called.
MOUSE_BUTTON_NAMES = {"middle": "Mouse 3 (Middle)", "x": "Mouse 4", "x2": "Mouse 5"}


def format_hotkey(hotkey: str) -> str:
    """A hotkey in words; for several (see hotkey_service.alternatives) one after the other with | between."""
    several = alternatives(hotkey)
    if len(several) > 1:
        return "  |  ".join(format_hotkey(one) for one in several)
    if hotkey.startswith("mouse "):
        button = hotkey.removeprefix("mouse ")
        return MOUSE_BUTTON_NAMES.get(button, f"Mouse {button.title()}")

    return " + ".join(_format_key_part(part) for part in split_hotkey(hotkey))


def hotkey_segments(hotkey: str, held: frozenset[str]) -> list[tuple[str, bool]]:
    """Break a hotkey's display text into (text, bold) runs.

    Each key name bolds on its own the moment it's held, and the "+" between
    two keys bolds only once both of its neighbors are held, so the label
    fills in piece by piece as the user presses the actual combo. Mouse
    hotkeys aren't "held" in a meaningful way, so they never bold.
    """
    several = alternatives(hotkey)
    if len(several) > 1:
        segments: list[tuple[str, bool]] = []
        for position, one in enumerate(several):
            if position:
                segments.append(("  |  ", False))
            segments += hotkey_segments(one, held)
        return segments
    if hotkey.startswith("mouse "):
        return [(format_hotkey(hotkey), False)]

    parts = split_hotkey(hotkey)
    held_flags = [part in held for part in parts]

    segments: list[tuple[str, bool]] = []
    for i, part in enumerate(parts):
        segments.append((_format_key_part(part), held_flags[i]))
        if i < len(parts) - 1:
            segments.append((" + ", held_flags[i] and held_flags[i + 1]))
    return segments


Cap = tuple[str, bool, "tuple | None"]


def caps_of(hotkey: str | None, held: frozenset[str] = frozenset()) -> list[Cap] | None:
    """The keys of a hotkey as (name, held, face), or None when there is no hotkey. face is (color, what is on it, its text
    color) for a controller's face button, drawn as a circle. `held` are the keys that look pressed down."""
    if hotkey is None:
        return None
    caps: list[Cap] = []
    for position, one in enumerate(alternatives(hotkey) or [hotkey]):
        if position:
            caps.append((DIVIDER, False, None))
        if one.startswith("mouse "):
            caps.append((format_hotkey(one), False, None))
            continue
        for part in split_hotkey(one):
            face = None
            if gamepad_service.is_pad_hotkey(part):
                button = part.removeprefix(gamepad_service.PREFIX)
                face = FACE_STYLES[gamepad_service.service.style()].get(button)
            caps.append((_format_key_part(part), part in held, face))
    return caps


def cap_font(base: QFont) -> QFont:
    """A little smaller than the text it sits with, so the caps fit its height."""
    font = QFont(base)
    size = font.pointSizeF()
    if size > 8:
        font.setPointSizeF(size - 1)
    return font


def widest_cap_font(base: QFont) -> QFont:
    """The cap font in bold, the widest it gets (when the row flashes), so what holds the caps doesn't change size."""
    font = cap_font(base)
    font.setBold(True)
    return font


def cap_height(base: QFont) -> int:
    return QFontMetrics(cap_font(base)).height() + 4


def _cap_width(name: str, face: tuple | None, metrics: QFontMetrics, height: int) -> int:
    """A face button is as wide as it is tall (a circle); the others fit their name."""
    if name == DIVIDER:
        return metrics.horizontalAdvance(DIVIDER) + CAP_GAP
    return height if face is not None else metrics.horizontalAdvance(name) + 2 * CAP_PADDING


def _cap_gaps(caps: list[Cap], base: QFont) -> list[int]:
    """The space before each cap: the width of "+" between the keys of one hotkey, a little more around a |."""
    gaps = [0]
    plus = QFontMetrics(widest_cap_font(base)).horizontalAdvance("+")  # The "+" is drawn in bold.
    for position in range(1, len(caps)):
        if DIVIDER in (caps[position][0], caps[position - 1][0]):
            gaps.append(CAP_GAP)
        else:
            gaps.append(CAP_GAP * 2 + plus)
    return gaps


def caps_width(caps: list[Cap], base: QFont) -> int:
    """How wide the caps are drawn, as widely as they get (bold), with the "+" between them."""
    metrics = QFontMetrics(widest_cap_font(base))
    height = cap_height(base)
    return sum(_cap_width(name, face, metrics, height) for name, _, face in caps) + sum(_cap_gaps(caps, base))


def paint_caps(painter: QPainter, area: QRectF, caps: list[Cap], base: QFont, text_color: QColor, max_height: float | None = None) -> None:
    """Draws the caps in the middle of `area`: a key cap for each key with a "+" between, a circle for a controller's face
    button. `base` is the font of the text they sit with, and text_color the color of the key names."""
    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    font = cap_font(base)
    metrics = QFontMetrics(font)
    height_wanted = cap_height(base)
    widths = [_cap_width(name, face, metrics, height_wanted) for name, _, face in caps]
    gaps = _cap_gaps(caps, base)
    total = sum(widths) + sum(gaps)
    height = min(height_wanted, max_height if max_height is not None else area.height())
    x = area.x() + (area.width() - total) / 2
    top = area.y() + (area.height() - height) / 2
    painter.setFont(font)
    for position, (name, held, face) in enumerate(caps):
        if position:
            # A "+" between the keys of one hotkey; nothing extra around a | (it has its own room).
            if gaps[position] > CAP_GAP:
                painter.setPen(text_color)
                painter.setFont(widest_cap_font(base))
                painter.drawText(QRectF(x, top, gaps[position], height), Qt.AlignmentFlag.AlignCenter, "+")
                painter.setFont(font)
            x += gaps[position]
        if name == DIVIDER:
            painter.setPen(text_color)
            painter.drawText(QRectF(x, top, widths[position], height), Qt.AlignmentFlag.AlignCenter, DIVIDER)
            x += widths[position]
            continue
        cap = QRectF(x + 0.5, top + 0.5, widths[position] - 1, height - 1)
        if face is not None:
            color, glyph, glyph_color = face
            painter.setBrush(QColor(color).darker(130) if held else QColor(color))
            painter.setPen(QColor(color).darker(150))
            painter.drawEllipse(cap)
            painter.setPen(QColor(glyph_color))
            painter.setFont(QFont("Segoe UI Symbol", font.pointSize(), QFont.Weight.Bold))
            painter.drawText(cap, Qt.AlignmentFlag.AlignCenter, glyph)
            painter.setFont(font)
            x += widths[position]
            continue
        painter.setBrush(CAP_HELD_COLOR if held else CAP_FACE_COLOR)
        painter.setPen(CAP_HELD_BORDER_COLOR if held else CAP_BORDER_COLOR)
        painter.drawRoundedRect(cap, 3, 3)
        painter.setPen(text_color)
        painter.drawText(cap, Qt.AlignmentFlag.AlignCenter, name)
        x += widths[position]
    painter.restore()


class HotkeyCaps(QWidget):
    """A hotkey drawn as key caps, where it is only shown and not pressed (a list of what a layout uses, say). The button
    that takes a new hotkey draws the same caps."""

    def __init__(self, hotkey: str | None = None, parent: QWidget | None = None, empty_text: str = "No hotkey") -> None:
        super().__init__(parent)
        self._empty_text = empty_text
        _live_caps.add(self)
        self._hotkey: str | None = None
        self.set_hotkey(hotkey)

    def set_hotkey(self, hotkey: str | None) -> None:
        self._hotkey = hotkey
        self.setAccessibleName(format_hotkey(hotkey) if hotkey else self._empty_text)
        self.updateGeometry()
        self.update()

    def sizeHint(self) -> QSize:
        caps = caps_of(self._hotkey)
        if caps is None:
            return QSize(QFontMetrics(self.font()).horizontalAdvance(self._empty_text) + 8, cap_height(self.font()) + 6)
        return QSize(caps_width(caps, self.font()) + 8, cap_height(self.font()) + 6)

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        caps = caps_of(self._hotkey)
        if caps is None:
            painter.setPen(QColor("#777777"))
            painter.drawText(self.rect().adjusted(4, 0, 0, 0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, self._empty_text)
            return
        paint_caps(painter, QRectF(self.rect()), caps, self.font(), self.palette().buttonText().color())


class HotkeyButton(QPushButton):
    """A push button showing a hotkey, whose label can bold individual key
    names separately.

    Once enable_live_key_feedback() has run, every HotkeyButton showing a
    hotkey (set_hotkey) bolds exactly the keys of it currently held, e.g.
    just "CTRL" while only Ctrl is down, then also "S" and the "+" once both
    are held - no per-button wiring needed. QPushButton's own text is plain,
    so the label is painted manually; the underlying text is kept in sync
    for accessibility and any native fallback rendering.
    """

    def __init__(self, text: str = "", parent: QWidget | None = None) -> None:
        super().__init__(text, parent)
        self._segments: list[tuple[str, bool]] = [(text, False)]
        # What the button says while it has no hotkey.
        self.empty_label = text
        self._hotkey: str | None = None
        # The keys of the hotkey that are held right now (their caps look pressed down).
        self._held: frozenset[str] = frozenset()
        _live_buttons.add(self)

    def set_hotkey(self, hotkey: str | None, empty_label: str) -> None:
        """Show hotkey (live-bolded while held), or empty_label if None."""
        self._hotkey = hotkey
        self._held = frozenset()
        self.update()
        self.updateGeometry()
        self.set_segments([(format_hotkey(hotkey) if hotkey else empty_label, False)])

    def set_label(self, text: str) -> None:
        """A temporary plain message (e.g. while capturing) instead of a hotkey."""
        self._hotkey = None
        self.updateGeometry()
        self.set_segments([(text, False)])

    def refresh(self) -> None:
        """Draws it again, e.g. after the look of the controller buttons or the key names was changed."""
        if self._hotkey is not None:
            self.set_segments(hotkey_segments(self._hotkey, self._held))
        self.updateGeometry()
        self.update()

    def set_segments(self, segments: list[tuple[str, bool]]) -> None:
        if segments == self._segments:
            return
        self._segments = segments
        super().setText("".join(text for text, _ in segments))
        self.update()

    def _on_held_keys(self, held: frozenset[str]) -> None:
        # Disabled while its own hotkey is being captured: leave the
        # capture's own label alone.
        if self._hotkey is not None and self.isEnabled():
            self._held = held
            self.set_segments(hotkey_segments(self._hotkey, held))
            self.update()

    def _caps(self) -> list[Cap] | None:
        """The keys of the hotkey, or None when the button shows plain text."""
        return caps_of(self._hotkey, self._held)

    def sizeHint(self) -> QSize:
        hint = super().sizeHint()
        caps = self._caps()
        if caps is None:
            return hint
        # Two pixels taller than a plain button, so the caps have room.
        return QSize(max(hint.width(), caps_width(caps, self.font()) + 16), max(hint.height(), cap_height(self.font()) + 6) + 2)

    def _paint_caps(self, painter: QStylePainter, caps: list[Cap]) -> None:
        if not self.isEnabled():
            painter.setOpacity(0.5)
        paint_caps(painter, QRectF(self.rect()), caps, self.font(), self.palette().buttonText().color(), self.height() - 6)

    def paintEvent(self, event) -> None:
        option = QStyleOptionButton()
        self.initStyleOption(option)
        option.text = ""

        painter = QStylePainter(self)
        painter.drawControl(QStyle.ControlElement.CE_PushButton, option)

        caps = self._caps()
        if caps is not None:
            self._paint_caps(painter, caps)
            return

        normal_font = QFont(self.font())
        normal_font.setBold(False)
        bold_font = QFont(self.font())
        bold_font.setBold(True)
        metrics = {False: QFontMetrics(normal_font), True: QFontMetrics(bold_font)}

        total_width = sum(metrics[bold].horizontalAdvance(text) for text, bold in self._segments)
        rect = self.rect()
        x = rect.center().x() - total_width // 2
        baseline_y = rect.top() + (rect.height() + metrics[False].ascent() - metrics[False].descent()) // 2

        for text, bold in self._segments:
            painter.setFont(bold_font if bold else normal_font)
            painter.drawText(x, baseline_y, text)
            x += metrics[bold].horizontalAdvance(text)


# Every HotkeyButton alive, for the held-key broadcast below. Weak, so a
# button doesn't outlive its window just by being listed here.
_live_buttons: "weakref.WeakSet[HotkeyButton]" = weakref.WeakSet()


class _HeldKeysBridge(QObject):
    # The key watch reports on the hotkey service's own thread; this carries
    # it onto the Qt thread before any button is touched.
    held_changed = Signal(object)


_bridge: _HeldKeysBridge | None = None


def enable_live_key_feedback(hotkey_service: HotkeyService) -> None:
    """Start bolding held keys on every HotkeyButton. Call once at startup;
    later calls do nothing."""
    global _bridge
    if _bridge is not None:
        return
    _bridge = _HeldKeysBridge()
    _bridge.held_changed.connect(_broadcast_held_keys)
    hotkey_service.watch_keys(lambda held: _bridge.held_changed.emit(held))


_live_caps: "weakref.WeakSet[HotkeyCaps]" = weakref.WeakSet()


def refresh_hotkey_buttons() -> None:
    """Every hotkey button and key cap is drawn again."""
    for caps in list(_live_caps):
        try:
            caps.set_hotkey(caps._hotkey)
        except RuntimeError:
            _live_caps.discard(caps)
    for button in list(_live_buttons):
        try:
            button.refresh()
        except RuntimeError:
            _live_buttons.discard(button)


def _broadcast_held_keys(held: frozenset[str]) -> None:
    for button in list(_live_buttons):
        try:
            button._on_held_keys(held)
        except RuntimeError:
            # Its Qt side was already destroyed (e.g. a removed area row).
            _live_buttons.discard(button)

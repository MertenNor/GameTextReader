"""The full-screen editor for drawing, moving and resizing several read areas at once."""
import logging
import math
import sys
from collections.abc import Callable
from dataclasses import dataclass

from PySide6.QtCore import QEvent, QPoint, QRect, QRectF, Qt, QTimer, Signal
from PySide6.QtGui import (
    QColor,
    QFont,
    QFontMetrics,
    QGuiApplication,
    QMouseEvent,
    QPainter,
    QPainterPath,
    QPen,
    QPixmap,
    QRegion,
)
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMenu,
    QMessageBox,
    QPushButton,
    QSlider,
    QTabBar,
    QVBoxLayout,
    QWidget,
)

from services.automation.screen_capture_service import capture_region
from ui.read_areas.box_color_dialog import choose_box_color
from ui.hotkeys.hotkey_button import cap_height, caps_of, caps_width, paint_caps
from ui import screens
from ui.read_areas.screen_snapshot import capture_virtual_desktop_snapshot, qpixmap_to_pil

if sys.platform == "win32":
    import ctypes

# Windows' own real API for excluding a window from any screen-capture call
# (including this app's own) while it stays fully, normally visible to the
# user's own eyes. Needs Windows 10 2004+; SetWindowDisplayAffinity returns 0
# on an older build, or - the real, confirmed reason it kept failing here -
# on a *translucent, per-pixel-alpha window* (WA_TranslucentBackground)
# regardless of Windows version. Confirmed directly on this machine (Windows
# 10 22H2, well past the version requirement): a plain opaque frameless
# always-on-top window accepted the flag, but an otherwise-identical window
# with WA_TranslucentBackground added was rejected every time.
#
# That rules this API out for the main editor overlay itself (it has to stay
# translucent - the whole point is seeing the dimmed desktop and the boxes'
# own see-through fill through it). It's used only for the toolbar and the
# box options panel below, both genuinely opaque top-level windows of their
# own now (see _ToolbarIsland/_BoxOptionsPanel) - applied once each, the
# first time that window is shown, never reverted.
#
# History worth keeping: two earlier attempts both looked plausible and both
# still flashed when the user tried them live. First, toggling the flag on
# then off around every Freeze press - verified pixel-correct (the capture
# genuinely excluded the toolbar) but toggling a window's display affinity
# forces a compositor surface rebuild, a separate, real source of on-screen
# flicker that pixel-correctness testing doesn't catch. Second, applying it
# once in __init__ before the window had real geometry or had ever been
# shown - silently failed (this API needs an actual shown top-level window),
# so every capture was quietly falling back to hide()/show(), the exact
# flicker being chased. That second failure is what led to actually probing
# the API directly and finding the real WA_TranslucentBackground constraint,
# rather than continuing to guess at timing.
_WDA_EXCLUDEFROMCAPTURE = 0x00000011


def _apply_capture_exclusion(widget: QWidget) -> bool:
    """Best-effort: excludes `widget`'s own top-level window from any screen
    capture. Only works for a genuinely opaque top-level window on Windows
    10 2004+ - see the constant's comment above. Returns whether it actually
    applied, so the caller knows whether it can rely on it."""
    if sys.platform != "win32":
        return False
    hwnd = int(widget.winId())
    return bool(ctypes.windll.user32.SetWindowDisplayAffinity(hwnd, _WDA_EXCLUDEFROMCAPTURE))


# How long a box that was just added stays lit, once, and then it is back to normal.
FLASH_MS = 250
FLASH_TICKS = 1
# Room kept around a box that is dragged when only its part of the window is painted again: its handles, its name label
# and the outline stick out from it.
DRAG_REPAINT_MARGIN = 80


@dataclass
class _MoveEdit:
    """A box moved or resized, to undo and redo."""

    key: object
    before: QRect
    after: QRect


@dataclass
class _DeleteEdit:
    """A box deleted, to undo (the area is made again) and redo (it is deleted again)."""

    key: object
    label: str
    rect: QRect
    color: QColor
    page: int = 0  # The page the box was on.


BORDER_WIDTH = 4
BORDER_COLOR = QColor(255, 0, 51)

LABEL_FONT = QFont("Segoe UI", 10, QFont.Weight.Bold)
CAPS_FONT = QFont("Segoe UI", 10)  # The font a hotkey's key caps are sized from.
LABEL_BACKGROUND = QColor(0, 0, 0, 180)
LABEL_TEXT_COLOR = QColor(255, 255, 255)

CENTER_HINT_TEXT = "Right-Click or Hold for Options"
CENTER_HINT_TEXT_TWO_LINES = "Right-Click or Hold\nfor Options"
# How long the left button is held on a box, without moving, to open its options, and how far it may move.
HOLD_FOR_OPTIONS_MS = 600
HOLD_MOVE_TOLERANCE = 5
# Less spare room than this between the hint and the box's edge, and the
# hint fades to 50% so it covers less of what's in the box.
CENTER_HINT_TIGHT_MARGIN = 12
CENTER_HINT_BACKGROUND = QColor(0, 0, 0, 170)
# A box's hotkey is written in its middle, under the hint. A box too small for it shows the hotkey in place of the hint, and
# one too small for even that gets it written outside, as near the box as there is room, leaving things in the way alone.
HOTKEY_GAP = 4
HOTKEY_OUTSIDE_PAD = 170  # Extra room around a dragged box to paint again, for a hotkey written outside it.

HANDLE_SIZE = 8
HANDLE_HIT_MARGIN = 10

# Where "Add Area" puts a new box: a fixed 200x200 box centered on the primary
# monitor, offset in a circular pattern (45 degrees per existing box) so
# repeated presses don't just stack new boxes on top of each other.
NEW_BOX_SIZE = 200
NEW_BOX_OFFSET_DISTANCE = 250
NEW_BOX_ANGLE_STEP_DEGREES = 45

_CORNERS = ("top_left", "top_right", "bottom_left", "bottom_right")


def _corner_point(rect: QRect, corner: str) -> QPoint:
    return {
        "top_left": rect.topLeft(),
        "top_right": rect.topRight(),
        "bottom_left": rect.bottomLeft(),
        "bottom_right": rect.bottomRight(),
    }[corner]


def _build_thin_divider(parent: QWidget) -> QFrame:
    # A plain 1px filled line - not the app's shared build_vertical_separator()
    # (used for the sidebar), which renders as a "sunken" 3D groove: thicker
    # and busier than what a toolbar needs, and changing that shared helper
    # would also change the sidebar's own already-tuned look.
    divider = QFrame(parent)
    divider.setFixedWidth(1)
    divider.setStyleSheet("background-color: #b5b5b5;")
    return divider


def _button_style(padding: str, extra: str = "") -> str:
    """Flat button colors with explicit hover/pressed states. The native
    Windows button look doesn't reliably show hover in these editor windows
    (they never take keyboard focus), so the colors are set here instead."""
    return (
        f"QPushButton {{ font-size: 13px; font-weight: bold; padding: {padding};"
        f" background-color: #e8e8e8; border: 1px solid #adadad; {extra} }}"
        "QPushButton:hover { background-color: #b4b4b4; border-color: #555555; }"
        "QPushButton:pressed { background-color: #888888; border-color: #333333; }"
    )


# Appended after _button_style(): explicit "on" colors for a checkable
# button, the app's own selection-highlight blue (see the sidebar), since
# native :checked styling alone didn't read as "on" clearly enough.
_TOGGLE_STYLE_EXTRA = (
    "QPushButton:checked { background-color: #cce4f7; border: 1px solid #5b9bd5; }"
    "QPushButton:checked:hover { background-color: #9ccbef; border-color: #2e6da4; }"
    "QPushButton:checked:pressed { background-color: #7fb8e6; border-color: #1f4f7a; }"
)
# Last, so a disabled button never shows hover/pressed colors.
_DISABLED_STYLE = "QPushButton:disabled { color: #a0a0a0; background-color: #ececec; border-color: #cfcfcf; }"


class _DragGrip(QWidget):
    """The zigzag column of dots at the toolbar's left edge, hinting that
    the toolbar can be dragged. Purely visual: it ignores mouse presses, so
    they fall through to _ToolbarIsland's own background-drag handling."""

    DOT_DIAMETER = 3
    DOT_STEP_Y = 4
    DOT_OFFSET_X = 4
    DOT_COUNT = 9
    DOT_COLOR = QColor("#8a8a8a")

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setFixedSize(
            self.DOT_OFFSET_X + self.DOT_DIAMETER,
            (self.DOT_COUNT - 1) * self.DOT_STEP_Y + self.DOT_DIAMETER,
        )
        self.setCursor(Qt.CursorShape.SizeAllCursor)
        self.setToolTip("Drag to move the toolbar")

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(self.DOT_COLOR)
        for i in range(self.DOT_COUNT):
            x = self.DOT_OFFSET_X if i % 2 else 0
            painter.drawEllipse(x, i * self.DOT_STEP_Y, self.DOT_DIAMETER, self.DOT_DIAMETER)


def _toggle_button_fixed_width(*label_variants: str) -> int:
    """A toggle button whose text changes on/off ("Freeze"/"Unfreeze") would otherwise resize itself - and the
    whole toolbar's layout along with it - every time it's toggled, which
    reads as a visible flash/jump even though nothing about the freeze
    capture itself is doing anything wrong. Sizing the button up front to
    fit whichever of its label variants is widest (matching the toolbar's
    own 13px bold button font) means toggling never changes its size."""
    font = QFont()
    font.setPixelSize(13)
    font.setBold(True)
    metrics = QFontMetrics(font)
    widest_line = max(
        metrics.horizontalAdvance(line)
        for text in label_variants
        for line in text.split("\n")
    )
    return widest_line + 30  # the toggle style's "padding: 6px 14px" plus its 1px border


class _ToolbarIsland(QWidget):
    """The toolbar's own panel: a real accessible-widget-holding frame the
    user can drag anywhere on screen by its background (not its buttons -
    a press that lands on a child button/slider is consumed by that child
    first, so this only ever fires for the panel's own empty space).

    A genuinely separate, opaque top-level window rather than a child of the
    main translucent overlay - the only way this app found to actually
    exclude it from Freeze Screen's capture with zero visible flicker (see
    _apply_capture_exclusion's comment: the exclusion API this app relies on
    rejects translucent windows outright, and the main overlay has to stay
    translucent). WindowDoesNotAcceptFocus keeps it from ever stealing
    keyboard focus away from the main overlay (Escape still needs to reach
    that window), even though its buttons remain perfectly clickable -
    Qt still delivers mouse clicks to whichever window is under the cursor
    regardless of which one currently holds keyboard focus."""

    # The toolbar was moved (dragged, or put at its start position).
    moved = Signal()

    def __init__(self) -> None:
        super().__init__()
        self.setWindowFlags(
            Qt.WindowType.FramelessWindowHint
            | Qt.WindowType.WindowStaysOnTopHint
            | Qt.WindowType.Tool
            | Qt.WindowType.WindowDoesNotAcceptFocus
        )
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        # A plain native-looking panel (standard Windows control face color,
        # a thin gray border, square corners) rather than a custom dark
        # rounded theme - deliberately leaves QPushButton/QCheckBox/QSlider
        # mostly unstyled below too, so Qt's own native "windows" style
        # renders them as ordinary Windows controls instead of a custom skin.
        self.setStyleSheet(
            "background-color: #f0f0f0;"
            "border: 1px solid #8a8a8a;"
        )
        self._drag_offset: QPoint | None = None
        self._capture_excluded = False

    def moveEvent(self, event) -> None:
        super().moveEvent(event)
        self.moved.emit()

    def showEvent(self, event) -> None:
        super().showEvent(event)
        if not self._capture_excluded:
            self._capture_excluded = _apply_capture_exclusion(self)
            logging.info(
                "Editor toolbar: capture exclusion %s",
                "applied" if self._capture_excluded else "unavailable",
            )

    def mousePressEvent(self, event: QMouseEvent) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            logging.info("Editor toolbar: drag start")
            self._drag_offset = event.globalPosition().toPoint() - self.pos()
        else:
            super().mousePressEvent(event)

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        if self._drag_offset is not None:
            self.move(event.globalPosition().toPoint() - self._drag_offset)
        else:
            super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            logging.info("Editor toolbar: drag end")
            self._drag_offset = None
        else:
            super().mouseReleaseEvent(event)


class _PageTabBar(QTabBar):
    """The page tabs. A double-click on a tab asks to rename it; a right-click opens its menu."""

    rename_asked = Signal(int)

    def mouseDoubleClickEvent(self, event: QMouseEvent) -> None:
        index = self.tabAt(event.position().toPoint())
        if index >= 0:
            self.rename_asked.emit(index)
        else:
            super().mouseDoubleClickEvent(event)


class _PageTabsIsland(QWidget):
    """The tabs under the toolbar, on its left side, like a web browser's tabs turned upside down: a tab for
    each page (its name and how many boxes are on it) and a + to add one. A separate opaque window for the same
    reasons as the toolbar (see _ToolbarIsland)."""

    tab_chosen = Signal(int)
    add_clicked = Signal()
    rename_asked = Signal(int)
    delete_asked = Signal(int)

    def __init__(self, can_delete) -> None:
        """can_delete: gives whether a page (its number) may be deleted."""
        super().__init__()
        self._can_delete = can_delete
        self.setWindowFlags(
            Qt.WindowType.FramelessWindowHint
            | Qt.WindowType.WindowStaysOnTopHint
            | Qt.WindowType.Tool
            | Qt.WindowType.WindowDoesNotAcceptFocus
        )
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        # No background of its own: only the tabs and the + are shown (see _update_mask).
        self.setStyleSheet("_PageTabsIsland { background-color: transparent; border: none; }")
        self._capture_excluded = False
        row = QHBoxLayout(self)
        row.setContentsMargins(6, 0, 6, 6)
        row.setSpacing(0)  # The tabs and the + touch each other.
        self._tabs = _PageTabBar(self)
        self._tabs.setShape(QTabBar.Shape.RoundedSouth)
        self._tabs.setDrawBase(False)
        self._tabs.setExpanding(False)
        self._tabs.setAccessibleName("Tabs")
        self._tabs.setStyleSheet(
            "QTabBar { border: none; background: transparent; }"
            "QTabBar::tab { font-size: 13px; font-weight: bold; padding: 6px 28px 6px 14px; color: #555555;"
            " background-color: #e0e0e0; border: 1px solid #adadad; border-top: none;"
            " border-radius: 0; margin: 0; }"
            "QTabBar::tab:first, QTabBar::tab:only-one { border-bottom-left-radius: 6px; }"
            "QTabBar::tab:selected { color: #000000; background-color: #ffffff; border-color: #5b9bd5; }"
            "QTabBar::tab:hover:!selected { background-color: #cfcfcf; }"
        )
        self._tabs.currentChanged.connect(lambda index: self.tab_chosen.emit(index) if index >= 0 else None)
        self._tabs.rename_asked.connect(self.rename_asked)
        self._tabs.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self._tabs.customContextMenuRequested.connect(self._on_menu)
        row.addWidget(self._tabs)
        self._add_button = QPushButton("+", self)
        self._add_button.setFixedWidth(32)
        # Looks like a tab: same colors, rounded bottom corners, no gap to the tab before it.
        self._add_button.setStyleSheet(
            "QPushButton { font-size: 15px; font-weight: bold; color: #555555; background-color: #e0e0e0;"
            " border: 1px solid #adadad; border-top: none; border-left: none;"
            " border-bottom-right-radius: 6px; padding: 0; }"
            "QPushButton:hover { background-color: #cfcfcf; }"
            "QPushButton:focus { border: 2px solid #000000; border-top: none; }"
        )
        self._add_button.setFixedHeight(self._tabs.sizeHint().height())
        self._add_button.setAccessibleName("Add Tab")
        self._add_button.setToolTip("Add a tab")
        self._add_button.clicked.connect(self.add_clicked)
        row.addWidget(self._add_button, 0, Qt.AlignmentFlag.AlignTop)

    def set_tabs(self, texts: list[str], current: int) -> None:
        """Shows these tab texts, the one at `current` chosen (no signal is sent for that)."""
        self._tabs.blockSignals(True)
        while self._tabs.count() > len(texts):
            self._tabs.removeTab(self._tabs.count() - 1)
        for index, text in enumerate(texts):
            if index < self._tabs.count():
                if self._tabs.tabText(index) != text:
                    self._tabs.setTabText(index, text)
            else:
                self._tabs.addTab(text)
                self._tabs.setTabButton(index, QTabBar.ButtonPosition.RightSide, self._close_button())
        self._tabs.setCurrentIndex(current)
        self._tabs.blockSignals(False)
        self._add_button.setFixedHeight(self._tabs.sizeHint().height())
        self.adjustSize()
        self._update_mask()

    def _close_button(self) -> QPushButton:
        """The x on a tab, like a browser's."""
        button = QPushButton("\u00d7", self._tabs)
        button.setFixedSize(18, 18)
        button.setCursor(Qt.CursorShape.PointingHandCursor)
        button.setStyleSheet(
            "QPushButton { border: none; background: transparent; font-size: 15px; font-weight: bold; color: #555555; padding: 0; }"
            "QPushButton:hover { background-color: #d0d0d0; border-radius: 9px; color: #000000; }"
        )
        button.setAccessibleName("Close tab")
        button.clicked.connect(lambda _checked=False, button=button: self._on_close_clicked(button))
        return button

    def _on_close_clicked(self, button: QPushButton) -> None:
        for index in range(self._tabs.count()):
            if self._tabs.tabButton(index, QTabBar.ButtonPosition.RightSide) is button:
                self.delete_asked.emit(index)
                return

    def _update_mask(self) -> None:
        """Only the tabs and the + are part of the window, so nothing else is drawn behind them."""
        # One strip from the first tab to the +, its two bottom corners rounded like the tabs' own, so no corner
        # shows what is behind the window.
        strip = self._add_button.geometry()
        for index in range(self._tabs.count()):
            rect = self._tabs.tabRect(index)
            strip = strip.united(QRect(self._tabs.mapTo(self, rect.topLeft()), rect.size()))
        radius = 6
        path = QPainterPath()
        # Rounded on all four corners, with the top part above the strip cut off by the intersection.
        path.addRoundedRect(QRectF(strip.adjusted(0, -radius, 0, 0)), radius, radius)
        mask = QRegion(path.toFillPolygon().toPolygon())
        self.setMask(mask.intersected(QRegion(strip)))

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._update_mask()

    def _on_menu(self, position: QPoint) -> None:
        index = self._tabs.tabAt(position)
        if index < 0:
            return
        menu = QMenu(self)
        menu.addAction("Rename Tab...").triggered.connect(lambda: self.rename_asked.emit(index))
        delete = menu.addAction("Delete Tab")
        delete.setEnabled(self._can_delete(index))
        delete.setToolTip("Only an empty tab can be deleted, and one tab always stays")
        delete.triggered.connect(lambda: self.delete_asked.emit(index))
        menu.exec(self._tabs.mapToGlobal(position))

    def showEvent(self, event) -> None:
        super().showEvent(event)
        if not self._capture_excluded:
            self._capture_excluded = _apply_capture_exclusion(self)


class _BoxOptionsPanel(QWidget):
    """A real, persistent panel of per-box actions (Change Name, Change
    Color, Set Hotkey, Go to Settings) docked to the right of whichever box
    it's currently open for - not a QMenu. A menu closes itself the instant
    any item is picked, which meant picking one option always ended the
    session; this stays open across several actions in a row (change the
    name, then also open the color picker, without right-clicking again
    each time) and only closes on ReadAreasEditorOverlay's own say-so, via
    hide()/open_for() - see its docstring for exactly when that happens.
    Real accessible QPushButtons throughout, same as the toolbar.

    Also a genuinely separate, opaque top-level window, same reasoning and
    same WindowDoesNotAcceptFocus treatment as _ToolbarIsland - this panel
    can be open while Freeze Screen is pressed, so it needs the same
    capture exclusion the toolbar gets."""

    def __init__(self) -> None:
        super().__init__()
        self.setWindowFlags(
            Qt.WindowType.FramelessWindowHint
            | Qt.WindowType.WindowStaysOnTopHint
            | Qt.WindowType.Tool
            | Qt.WindowType.WindowDoesNotAcceptFocus
        )
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.setStyleSheet(
            "background-color: #f0f0f0;"
            "border: 1px solid #8a8a8a;"
        )
        self._capture_excluded = False
        layout = QVBoxLayout(self)
        layout.setContentsMargins(6, 6, 6, 6)
        layout.setSpacing(4)

        button_style = _button_style("6px 12px", "text-align: left;") + _DISABLED_STYLE

        self.set_hotkey_button = QPushButton("Set Hotkey", self)
        self.change_name_button = QPushButton("Change Name", self)
        self.change_color_button = QPushButton("Change Color", self)
        self.read_button = QPushButton("Read", self)
        self.read_button.setAccessibleDescription("Read this area aloud now")
        self.settings_button = QPushButton("Open Settings", self)
        self.delete_button = QPushButton("Delete Area", self)
        self.delete_button.setAccessibleDescription("Remove this area")
        for button in (
            self.set_hotkey_button,
            self.change_name_button,
            self.change_color_button,
            self.read_button,
            self.settings_button,
            self.delete_button,
        ):
            button.setStyleSheet(button_style)
            layout.addWidget(button)

        self.hide()

    def showEvent(self, event) -> None:
        super().showEvent(event)
        if not self._capture_excluded:
            self._capture_excluded = _apply_capture_exclusion(self)
            logging.info(
                "Editor options panel: capture exclusion %s",
                "applied" if self._capture_excluded else "unavailable",
            )


class ReadAreasEditorOverlay(QWidget):
    """Full-desktop overlay showing every Read Area's box at once, with a
    real, moveable toolbar panel:
    Transparency, Freeze Screen, Undo, Redo, Add Area, Done.

    - Add Area drops a new box at a default size/position (not drawn by
      hand), each in its area's own saved color (stable per box).
    - Drag a box to move it, drag one of its corners to resize it - applies
      live, immediately.
    - A box's options (right-click it, or hold the left button on it): Set Hotkey, Change Name, Change Color,
      Read, Open Settings and Delete Area, which removes it for real (the row is destroyed, not just hidden).
    - Freeze Screen swaps the live desktop behind the boxes for a frozen
      snapshot (same technique as AreaSelectorOverlay's own freeze), so a
      moving/changing game screen doesn't shift under you while
      positioning boxes; "Always On" makes new editor sessions start
      frozen automatically (remembered only for this run of the app - not
      written to disk, since there's no general settings-persistence file
      this belongs in yet).
    - Undo/Redo cover move/resize only, not add/delete: an add or a delete
      already has a real, immediate effect on the actual ReadAreaRow/table
      (a real widget gets created or destroyed) rather than living only in
      this overlay's own state, so "undo" would mean resurrecting an
      already-destroyed row - out of scope here, not forgotten.
    - Transparency only dims the boxes/handles/labels, never the toolbar -
      the toolbar is a real widget the user needs to keep reading/using
      regardless of how see-through the boxes are set.

    Mouse-only by design for actually manipulating boxes (a drag/resize
    canvas has nothing for a screen reader to read) - every toolbar control is
    a normal accessible widget sitting on top of the overlay, not anything
    painted.

    Boxes are identified by an opaque `key` the caller chooses (in practice,
    the ReadAreaRow each box belongs to) - this overlay doesn't know or care
    what a key actually is, it just reports it back on box_changed/
    box_deleted, and lets the caller register a new box's real key via
    register_new_box() once the caller has created the corresponding row.
    """

    box_added = Signal(QRect)
    box_changed = Signal(object, QRect)
    # A box is being dragged: (key, where it is now).
    box_moving = Signal(object, QRect)
    box_deleted = Signal(object)
    name_change_requested = Signal(object, str)
    # Asked before a box is renamed: (key, new name) -> whether the name is free. The page answers (and says why
    # when it isn't).
    name_check = None
    # Gives the hotkey (the raw one, or None) of a box, by its key. Set by the owner.
    hotkey_of = None
    # The pages were changed in the editor: their names, in order, and the number of the page that was deleted
    # (-1 when none was). Only an empty page is ever deleted.
    pages_edited = Signal(object, int)
    color_change_requested = Signal(object, str)
    # (key, PIL image of the box's area, captured without this overlay in it)
    read_requested = Signal(object, object)
    hotkey_requested = Signal(object)
    settings_requested = Signal(object)
    always_freeze_changed = Signal(bool)
    closed = Signal()
    # Whether a click outside the toolbar and the boxes closes the editor (an option in Settings).
    close_on_outside_click = False

    def __init__(
        self,
        boxes: list[tuple[object, str, QRect, str]],
        always_freeze: bool = False,
        pages: list[str] | None = None,
        box_pages: dict | None = None,
        current_page: int = 0,
    ) -> None:
        super().__init__()
        # The boxes are kept for each page; _boxes is always the dict of the page being shown, so everything that
        # works with _boxes works with that page only.
        self._page_names: list[str] = list(pages) if pages else ["Tab 1"]
        self._stash: list[dict[object, tuple[str, QRect, QColor]]] = [{} for _ in self._page_names]
        for key, label, rect, color in boxes:
            page = min(max((box_pages or {}).get(key, 0), 0), len(self._stash) - 1)
            self._stash[page][key] = (label, rect, QColor(color))
        self._current_page = min(max(current_page, 0), len(self._stash) - 1)
        self._boxes: dict[object, tuple[str, QRect, QColor]] = self._stash[self._current_page]
        self._box_opacity = 0.6
        self._frozen = False
        self._frozen_pixmap: QPixmap | None = None

        self.setWindowFlags(
            Qt.WindowType.FramelessWindowHint
            | Qt.WindowType.WindowStaysOnTopHint
            | Qt.WindowType.Tool
        )
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        # This window itself can never be excluded from capture - it's
        # translucent, and the exclusion API rejects translucent windows
        # outright (see _apply_capture_exclusion's comment). Box outlines
        # are instead kept out of a capture by briefly not drawing them -
        # see _suppress_boxes_for_capture / _capture_clean_snapshot.
        self._suppress_boxes_for_capture = False
        # Paints nothing at all (not even the dim) for one grab, so a Read
        # from the editor sees the real screen under this overlay.
        self._suppress_all_for_capture = False

        virtual_geometry = QRect()
        for screen in screens.screens_in_use():
            virtual_geometry = virtual_geometry.united(screen.geometry())
        self.setGeometry(virtual_geometry)

        self._drag_mode: str | None = None  # "move", "resize"
        self._drag_key: object | None = None
        self._drag_corner: str | None = None
        self._drag_origin = QPoint()
        self._drag_rect = QRect()
        self._drag_start_rect = QRect()
        self._repaint_pending = False
        # The part of the window to paint again after a drag step (None: all of it), and the part last painted for the box.
        self._dirty: QRect | None = None
        self._drag_painted_rect = QRect()

        # Holding the left button on a box without moving opens its options (see mousePressEvent).
        self._hold_timer = QTimer(self)
        self._hold_timer.setSingleShot(True)
        self._hold_timer.setInterval(HOLD_FOR_OPTIONS_MS)
        self._hold_timer.timeout.connect(self._on_held)
        # Each entry: (key, rect_before, rect_after). A new move/resize
        # clears the redo stack, same as any normal undo/redo history.
        self._undo_stack: list[_MoveEdit | _DeleteEdit] = []
        self._redo_stack: list[_MoveEdit | _DeleteEdit] = []
        # Set by the owner: makes a deleted area again, given the key it had, and returns its new key (None if it
        # can't be made again).
        self.restore_box: Callable[[object], object | None] = lambda key: None

        self._toolbar = self._build_toolbar()
        self._tabs_island = _PageTabsIsland(self._can_delete_page)
        self._toolbar.moved.connect(self._position_tabs)
        self._tabs_island.tab_chosen.connect(self._choose_page)
        self._tabs_island.add_clicked.connect(self._add_page)
        self._tabs_island.rename_asked.connect(self._rename_page)
        self._tabs_island.delete_asked.connect(self._ask_delete_page)
        # The box count on each tab follows what is added and deleted.
        self._tabs_timer = QTimer(self)
        self._tabs_timer.setInterval(300)
        self._tabs_timer.timeout.connect(self._refresh_tabs)

        # A box that was just added lights up once, so it is plain which one it is (see flash_box).
        self._flash_key: object | None = None
        self._flash_on = False
        self._flash_ticks = 0
        self._flash_timer = QTimer(self)
        self._flash_timer.setInterval(FLASH_MS)
        self._flash_timer.timeout.connect(self._on_flash_tick)
        # A flash that was asked for with a delay: the box, and the timer that waits.
        self._flash_waiting_key: object | None = None
        self._flash_delay_timer = QTimer(self)
        self._flash_delay_timer.setSingleShot(True)
        self._flash_delay_timer.timeout.connect(lambda: self.flash_box(self._flash_waiting_key))

        self._options_panel_key: object | None = None
        self._options_panel = _BoxOptionsPanel()
        self._options_panel.read_button.clicked.connect(self._on_panel_read_clicked)
        self._options_panel.change_name_button.clicked.connect(self._on_panel_change_name_clicked)
        self._options_panel.change_color_button.clicked.connect(self._on_panel_change_color_clicked)
        self._options_panel.set_hotkey_button.clicked.connect(self._on_panel_set_hotkey_clicked)
        self._options_panel.settings_button.clicked.connect(self._on_panel_settings_clicked)
        self._options_panel.delete_button.clicked.connect(self._on_panel_delete_clicked)

        # In-place rename: a text field laid over a box's name label,
        # opened by right-clicking or double-clicking that label.
        self._name_edit_key: object | None = None
        self._name_editor = QLineEdit(self)
        self._name_editor.setFont(LABEL_FONT)
        self._name_editor.setStyleSheet(
            "QLineEdit { background-color: black; color: white; border: 2px solid #5b9bd5; padding: 0 4px; }"
        )
        self._name_editor.setAccessibleName("Area name")
        self._name_editor.returnPressed.connect(self._finish_name_edit)
        self._name_editor.hide()

        if always_freeze:
            # Set directly rather than via the checkbox's toggled signal,
            # since the toolbar's own widgets (and this overlay itself)
            # aren't shown yet - nothing to capture a clean snapshot of
            # would be wrong here regardless, but there's no reason to
            # round-trip through the signal for the very first frame.
            self._always_freeze_checkbox.setChecked(True)
            self.set_frozen(True)

    def _build_toolbar(self) -> _ToolbarIsland:
        toolbar = _ToolbarIsland()
        layout = QHBoxLayout(toolbar)
        layout.setContentsMargins(12, 8, 12, 8)
        layout.setSpacing(10)

        # Bigger/bolder for visibility. Sections are separated by plain
        # vertical line dividers rather than boxed/titled groups - just
        # enough to show where one set of related controls ends and the
        # next begins.
        self._button_style = _button_style("6px 14px") + _DISABLED_STYLE
        self._toggle_style = _button_style("6px 14px") + _TOGGLE_STYLE_EXTRA + _DISABLED_STYLE

        layout.addWidget(_DragGrip(toolbar))

        transparency_label = QLabel("Transparency:", toolbar)
        transparency_label.setStyleSheet("font-size: 13px; font-weight: bold; border: none;")
        layout.addWidget(transparency_label)
        self._transparency_slider = QSlider(Qt.Orientation.Horizontal, toolbar)
        self._transparency_slider.setStyleSheet("border: none;")
        self._transparency_slider.setRange(10, 100)
        self._transparency_slider.setValue(60)
        self._transparency_slider.setFixedWidth(110)
        self._transparency_slider.setMinimumHeight(24)
        self._transparency_slider.setAccessibleName("Box transparency")
        self._transparency_slider.valueChanged.connect(self._on_transparency_changed)
        layout.addWidget(self._transparency_slider)

        layout.addWidget(_build_thin_divider(toolbar))

        self._freeze_button = QPushButton("Freeze\nScreen", toolbar)
        self._freeze_button.setStyleSheet(self._toggle_style)
        self._freeze_button.setFixedWidth(_toggle_button_fixed_width("Freeze\nScreen", "Unfreeze\nScreen"))
        self._freeze_button.setAccessibleDescription(
            "Freeze the desktop behind the boxes so a moving screen doesn't shift under you"
        )
        self._freeze_button.setCheckable(True)
        self._freeze_button.toggled.connect(self._on_freeze_toggled)
        layout.addWidget(self._freeze_button)
        self._always_freeze_checkbox = QCheckBox("Always\nFreeze", toolbar)
        self._always_freeze_checkbox.setStyleSheet("font-size: 13px; font-weight: bold; border: none;")
        self._always_freeze_checkbox.setAccessibleDescription(
            "Start every future Read Area Editor session already frozen"
        )
        self._always_freeze_checkbox.toggled.connect(self._on_always_freeze_toggled)
        layout.addWidget(self._always_freeze_checkbox)

        layout.addWidget(_build_thin_divider(toolbar))

        self._undo_button = QPushButton("Undo", toolbar)
        self._undo_button.setStyleSheet(self._button_style)
        self._undo_button.setAccessibleDescription("Undo the last move or resize")
        self._undo_button.clicked.connect(self._on_undo_clicked)
        layout.addWidget(self._undo_button)
        self._redo_button = QPushButton("Redo", toolbar)
        self._redo_button.setStyleSheet(self._button_style)
        self._redo_button.setAccessibleDescription("Redo the last undone move or resize")
        self._redo_button.clicked.connect(self._on_redo_clicked)
        layout.addWidget(self._redo_button)

        layout.addWidget(_build_thin_divider(toolbar))

        self._add_button = QPushButton("+ Add Read Area", toolbar)
        self._add_button.setStyleSheet(self._button_style)
        self._add_button.setAccessibleDescription(
            "Add a new Read Area box at a default position, ready to drag into place"
        )
        self._add_button.clicked.connect(self._on_add_clicked)
        layout.addWidget(self._add_button)

        layout.addWidget(_build_thin_divider(toolbar))

        self._done_button = QPushButton("Done", toolbar)
        self._done_button.setStyleSheet(self._button_style)
        self._done_button.setAccessibleDescription("Close the Read Area Editor")
        # Closed a moment later, not inside the button's own click: closing the editor lets go of the toolbar this
        # button is in, and a window that is deleted while one of its buttons is still handling a click crashes.
        self._done_button.clicked.connect(lambda: QTimer.singleShot(0, self.close))
        layout.addWidget(self._done_button)

        self._update_undo_redo_buttons()
        return toolbar

    def showEvent(self, event) -> None:
        super().showEvent(event)
        # Activate/raise the main overlay first, *then* show and raise the
        # toolbar - both are now separate top-level "always on top" windows,
        # so the order actually matters (unlike when the toolbar was just a
        # child widget): raising the main overlay after the toolbar would
        # put the overlay's own dim scrim back on top, hiding the toolbar
        # behind it.
        self.force_activate()
        self._toolbar.show()
        self._toolbar.adjustSize()
        self._position_toolbar()
        self._toolbar.raise_()
        self._tabs_island.show()
        self._refresh_tabs()
        self._position_tabs()
        self._tabs_island.raise_()
        self._tabs_timer.start()

    def _position_toolbar(self) -> None:
        # Top-center of the primary monitor specifically, not the virtual
        # desktop's own top-center - on a
        # multi-monitor setup those can be two very different places. Just
        # the starting position - the user can drag it anywhere afterward.
        # Global screen coordinates now that the toolbar is its own
        # top-level window, not a child positioned relative to this one.
        primary = QGuiApplication.primaryScreen()
        screen_rect = primary.geometry() if primary is not None else self.geometry()
        self._toolbar.move(screen_rect.center().x() - self._toolbar.width() // 2, screen_rect.top() + 16)

    def _position_tabs(self) -> None:
        """Under the toolbar, at its left edge."""
        self._tabs_island.move(self._toolbar.x(), self._toolbar.y() + self._toolbar.height() - 1)

    # -- pages ---------------------------------------------------------------------------------

    @property
    def current_page(self) -> int:
        return self._current_page

    def _refresh_tabs(self) -> None:
        texts = [f"{name} ({len(boxes)})" for name, boxes in zip(self._page_names, self._stash)]
        self._tabs_island.set_tabs(texts, self._current_page)

    def _can_delete_page(self, index: int) -> bool:
        return len(self._page_names) > 1 and not self._stash[index]

    def _choose_page(self, index: int) -> None:
        if index == self._current_page or not 0 <= index < len(self._stash):
            return
        self._finish_name_edit()
        self._close_options_panel()
        self._hold_timer.stop()
        self._current_page = index
        self._boxes = self._stash[index]
        self._refresh_tabs()
        self.update()

    def _show_page_of(self, key: object) -> None:
        """Goes to the page a box is on (Undo and Redo can reach a box on another page)."""
        for index, boxes in enumerate(self._stash):
            if key in boxes:
                self._choose_page(index)
                return

    def _add_page(self) -> None:
        number = len(self._page_names) + 1
        while f"Tab {number}" in self._page_names:
            number += 1
        self._page_names.append(f"Tab {number}")
        self._stash.append({})
        self.pages_edited.emit(list(self._page_names), -1)
        self._choose_page(len(self._stash) - 1)
        self._refresh_tabs()

    def _rename_page(self, index: int) -> None:
        if not 0 <= index < len(self._page_names):
            return
        name, accepted = QInputDialog.getText(self, "Rename Tab", "Tab name:", text=self._page_names[index])
        self._raise_child_windows()
        name = name.strip()
        if not accepted or not name or name == self._page_names[index]:
            return
        if any(other.casefold() == name.casefold() for number, other in enumerate(self._page_names) if number != index):
            QMessageBox.information(self, "Rename Tab", f'Another tab is already called "{name}".')
            self._raise_child_windows()
            return
        self._page_names[index] = name
        self.pages_edited.emit(list(self._page_names), -1)
        self._refresh_tabs()

    def _ask_delete_page(self, index: int) -> None:
        """The x of a tab (or Delete Tab in its menu): says why a tab can't go, or asks before it does."""
        if not 0 <= index < len(self._page_names):
            return
        name = self._page_names[index]
        if len(self._page_names) <= 1:
            QMessageBox.information(self, "Delete Tab", "One tab always stays, so this one can't be deleted.")
        elif self._stash[index]:
            count = len(self._stash[index])
            QMessageBox.information(
                self,
                "Delete Tab",
                f'"{name}" still has {count} {"box" if count == 1 else "boxes"} on it. '
                "Only an empty tab can be deleted, so move or delete them first.",
            )
        else:
            answer = QMessageBox.question(
                self,
                "Delete Tab",
                f'Delete the tab "{name}"?',
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            self._raise_child_windows()
            if answer == QMessageBox.StandardButton.Yes:
                self._delete_page(index)
            return
        self._raise_child_windows()

    def _delete_page(self, index: int) -> None:
        if not self._can_delete_page(index):
            return
        del self._page_names[index]
        del self._stash[index]
        for edit in (*self._undo_stack, *self._redo_stack):
            if isinstance(edit, _DeleteEdit) and edit.page > index:
                edit.page -= 1
        if self._current_page == index:
            self._current_page = min(index, len(self._stash) - 1)
        elif self._current_page > index:
            self._current_page -= 1
        self._boxes = self._stash[self._current_page]
        self._close_options_panel()
        self.pages_edited.emit(list(self._page_names), index)
        self._refresh_tabs()
        self.update()

    def force_activate(self) -> None:
        self.raise_()
        self.activateWindow()
        self.setFocus(Qt.FocusReason.OtherFocusReason)

    def _raise_child_windows(self) -> None:
        self._toolbar.raise_()
        self._tabs_island.raise_()
        if self._options_panel_key is not None:
            self._options_panel.raise_()

    def event(self, event) -> bool:
        # Whenever this window becomes the active one again, re-raise the
        # toolbar/panel above it. Windows reactivates a modal dialog's owner
        # (this window) as part of tearing the dialog down - Change Name,
        # Change Color, Set Hotkey, anything - which puts this translucent
        # window back on top of the toolbar's own separate top-level window.
        # The toolbar stays perfectly visible throughout (the thing now on
        # top of it is translucent) but silently stops receiving any clicks
        # at all, since they land on this window instead. A one-off raise
        # called only from the specific dialogs this class itself opens
        # (tried first) turned out not to be enough - the OS's own
        # reactivation can arrive slightly *after* that call, undoing it -
        # and it can't cover a dialog owned by a different class at all
        # (Set Hotkey's capture dialog lives in ReadAreasPage). Reacting to
        # every real WindowActivate event this window receives, regardless
        # of what caused it, covers all of that in one place instead of
        # chasing each dialog-opening call site individually.
        if event.type() == QEvent.Type.WindowActivate:
            self._raise_child_windows()
            self.update()  # A hotkey may have been set meanwhile, and it is written on its box.
        return super().event(event)

    def set_box_rect(self, key: object, rect: QRect) -> None:
        """The owner moved a box (Move It Into the Screen)."""
        for boxes in self._stash:
            if key in boxes:
                label, _old, color = boxes[key]
                boxes[key] = (label, QRect(rect), color)
        self.update()

    def register_new_box(self, key: object, label: str, rect: QRect, color: str) -> None:
        """Called by the owner right after it turns a box_added signal into
        a real row, so this box can be moved/resized in the same session."""
        self._boxes[key] = (label, rect, QColor(color))
        self.update()

    def closeEvent(self, event) -> None:
        self._finish_name_edit()
        # The toolbar and options panel are separate top-level windows now,
        # not children - closing this window doesn't automatically close
        # them, so they'd otherwise linger on screen after Done/Escape.
        self._tabs_timer.stop()
        self._toolbar.close()
        self._tabs_island.close()
        self._options_panel.close()
        self.closed.emit()
        super().closeEvent(event)

    def _on_transparency_changed(self, value: int) -> None:
        self._box_opacity = value / 100.0
        self.update()

    def set_frozen(self, frozen: bool) -> None:
        logging.info("Editor: Freeze Screen toggled to %s", frozen)
        self._frozen = frozen
        self._frozen_pixmap = self._capture_clean_snapshot() if frozen else None
        logging.info("Editor: Freeze Screen toggle handled")
        self._freeze_button.blockSignals(True)
        self._freeze_button.setChecked(frozen)
        self._freeze_button.blockSignals(False)
        # Explicit text feedback, as the other toggles do -
        # not relying on the checked-state color alone to communicate this.
        self._freeze_button.setText("Unfreeze\nScreen" if frozen else "Freeze\nScreen")
        self.update()

    def _capture_clean_snapshot(self) -> QPixmap:
        # The toolbar and options panel are separate, opaque top-level
        # windows now, permanently excluded from capture on their own (see
        # _apply_capture_exclusion) - nothing to do for them here at all,
        # they simply never show up in the grab below.
        #
        # Box outlines can't get that same treatment (they're painted on
        # this window, which has to stay translucent), so they're kept out
        # of the frozen snapshot the more direct way: stop drawing them for
        # one repaint, grab, then draw them again. This is a real, brief,
        # on-screen change - unlike the toolbar's exclusion, which has zero
        # visible effect - but it's small (a handful of thin outlines, not
        # a whole panel) and this is the only technique available for
        # content that has to live on a translucent window.
        #
        # Uses update() + processEvents(), not repaint(): this window is a
        # full-virtual-desktop translucent layered window, and this file
        # already has one documented case (see the mouseMoveEvent repaint
        # coalescing above) of forcing an immediate repaint of exactly this
        # kind of window being a real source of native-level crashes on some
        # Windows/GPU driver combinations. update() lets Qt's own event loop
        # (pumped here via processEvents(), the same technique the old
        # hide()-based capture already relied on) schedule and run the
        # repaint normally instead of forcing it through immediately.
        logging.info("Editor: suppressing box paint for capture")
        self._suppress_boxes_for_capture = True
        self.update()
        QApplication.processEvents()
        logging.info("Editor: box-suppressed repaint done, grabbing screen(s)")
        try:
            pixmap = capture_virtual_desktop_snapshot(self.size(), self.geometry().topLeft())
            logging.info("Editor: screen grab complete")
            return pixmap
        finally:
            self._suppress_boxes_for_capture = False
            self.update()
            logging.info("Editor: box paint restored")

    def _on_freeze_toggled(self, checked: bool) -> None:
        self.set_frozen(checked)

    def _on_always_freeze_toggled(self, checked: bool) -> None:
        self.always_freeze_changed.emit(checked)
        if checked:
            self.set_frozen(True)

    def _on_add_clicked(self) -> None:
        logging.info("Editor: Add Area button clicked (%d box(es) currently)", len(self._boxes))
        rect = self._default_new_rect()
        logging.info("Editor: default rect computed: %s", rect)
        self.box_added.emit(rect)
        logging.info("Editor: box_added signal emission returned")

    def _default_new_rect(self) -> QRect:
        primary = QGuiApplication.primaryScreen()
        center = primary.geometry().center() if primary is not None else self.geometry().center()

        angle = math.radians((len(self._boxes) * NEW_BOX_ANGLE_STEP_DEGREES) % 360)
        offset_x = int(NEW_BOX_OFFSET_DISTANCE * math.cos(angle))
        offset_y = int(NEW_BOX_OFFSET_DISTANCE * math.sin(angle))

        half = NEW_BOX_SIZE // 2
        return QRect(
            center.x() - half + offset_x,
            center.y() - half + offset_y,
            NEW_BOX_SIZE,
            NEW_BOX_SIZE,
        )

    def _update_undo_redo_buttons(self) -> None:
        self._undo_button.setEnabled(bool(self._undo_stack))
        self._redo_button.setEnabled(bool(self._redo_stack))

    def _replace_key(self, old: object, new: object) -> None:
        """An area made again has a new key: the edits that are still to undo or redo follow it."""
        for edit in (*self._undo_stack, *self._redo_stack):
            if edit.key is old:
                edit.key = new

    def _on_undo_clicked(self) -> None:
        if not self._undo_stack:
            return
        edit = self._undo_stack.pop()
        if isinstance(edit, _DeleteEdit):
            new_key = self.restore_box(edit.key)
            if new_key is None:
                self._update_undo_redo_buttons()
                return
            page = min(edit.page, len(self._stash) - 1)
            self._choose_page(page)
            self._boxes[new_key] = (edit.label, edit.rect, edit.color)
            self._replace_key(edit.key, new_key)
            edit.key = new_key
            self._redo_stack.append(edit)
            self._update_undo_redo_buttons()
            self.update()
            return
        self._redo_stack.append(edit)
        self._show_page_of(edit.key)
        self._set_box_rect(edit.key, edit.before)
        self.box_changed.emit(edit.key, edit.before)
        self._update_undo_redo_buttons()
        self.update()

    def _on_redo_clicked(self) -> None:
        if not self._redo_stack:
            return
        edit = self._redo_stack.pop()
        if isinstance(edit, _DeleteEdit):
            self._show_page_of(edit.key)
            self._delete_box(edit.key, keep_redo=True)
            return
        self._undo_stack.append(edit)
        self._show_page_of(edit.key)
        self._set_box_rect(edit.key, edit.after)
        self.box_changed.emit(edit.key, edit.after)
        self._update_undo_redo_buttons()
        self.update()

    def _hit_test(self, pos: QPoint) -> tuple[str | None, object | None, str | None]:
        for key, (_label, rect, _color) in reversed(list(self._boxes.items())):
            for corner in _CORNERS:
                if (_corner_point(rect, corner) - pos).manhattanLength() <= HANDLE_HIT_MARGIN:
                    return "resize", key, corner
        for key, (_label, rect, _color) in reversed(list(self._boxes.items())):
            if rect.contains(pos):
                return "move", key, None
        return None, None, None

    def _set_box_rect(self, key: object, rect: QRect) -> None:
        label, _, color = self._boxes[key]
        self._boxes[key] = (label, rect, color)

    def _delete_box(self, key: object, keep_redo: bool = False) -> None:
        """Removes a box; Undo makes the area again. keep_redo: this is a redo, so what can still be redone stays."""
        if key not in self._boxes:
            return
        logging.info("Editor: deleting box %r", key)
        label, rect, color = self._boxes.pop(key)
        self._undo_stack.append(_DeleteEdit(key, label, QRect(rect), QColor(color), self._current_page))
        if not keep_redo:
            self._redo_stack.clear()
        self._update_undo_redo_buttons()
        self.box_deleted.emit(key)
        self.update()

    def _box_at(self, pos: QPoint) -> object | None:
        for key, (_label, rect, _color) in reversed(list(self._boxes.items())):
            if rect.contains(pos):
                return key
        return None

    def _open_options_panel(self, key: object) -> None:
        self._options_panel_key = key
        self._position_options_panel(key)
        self._options_panel.show()
        self._options_panel.raise_()

    def _close_options_panel(self) -> None:
        if self._options_panel_key is None:
            return
        self._options_panel_key = None
        self._options_panel.hide()

    def _position_options_panel(self, key: object) -> None:
        # Box rects are already stored in global screen coordinates (same
        # coordinates mousePressEvent/_hit_test hit-test against), and the
        # panel is a top-level window now too, so no local/global
        # translation is needed here at all.
        _label, rect, _color = self._boxes[key]
        self._options_panel.adjustSize()
        width = self._options_panel.width()
        height = self._options_panel.height()

        # The monitor the box is on, not the whole virtual desktop, so the
        # panel never lands in a gap between monitors or past this one's edge.
        screen = QGuiApplication.screenAt(rect.center()) or QGuiApplication.primaryScreen()
        bounds = screen.geometry() if screen is not None else self.geometry()

        if rect.bottom() > bounds.bottom():
            # Box runs off the bottom of the screen: panel goes above it.
            x, y = rect.left(), rect.top() - height - 8
        elif rect.top() < bounds.top():
            # Box runs off the top of the screen: panel goes below it.
            x, y = rect.left(), rect.bottom() + 8
        else:
            # Beside the box: right side, or left if the right has no room.
            x = rect.right() + 8
            if x + width > bounds.right():
                x = rect.left() - width - 8
            y = rect.top()

        # Whatever the placement, never let any part of the panel go off screen.
        x = max(bounds.left(), min(x, bounds.right() - width + 1))
        y = max(bounds.top(), min(y, bounds.bottom() - height + 1))
        self._options_panel.move(x, y)

    def _on_panel_delete_clicked(self) -> None:
        key = self._options_panel_key
        if key is None:
            return
        self._close_options_panel()
        self._delete_box(key)

    def _on_held(self) -> None:
        """The left button was held on a box without moving: its options open, as with a right-click."""
        key = self._drag_key
        if self._drag_mode is None or key is None or key not in self._boxes:
            return
        # No move or resize after all: the box goes back to where it was.
        self._set_box_rect(key, self._drag_start_rect)
        self._drag_mode = None
        self._drag_key = None
        self._drag_corner = None
        self._open_options_panel(key)
        self.update()

    def _on_panel_read_clicked(self) -> None:
        if self._options_panel_key is None:
            return
        key = self._options_panel_key
        _label, rect, _color = self._boxes[key]
        self.read_requested.emit(key, self._capture_area_without_overlay(rect))

    def _capture_area_without_overlay(self, rect: QRect):
        """The pixels under a box as the game shows them, without this
        overlay's dim or box colors in the way. Frozen: cropped straight
        from the frozen snapshot (no flicker). Live: this overlay paints
        nothing for one repaint while the region is grabbed - the same
        brief blink Freeze Screen's own clean capture already has."""
        if self._frozen_pixmap is not None:
            local = rect.translated(-self.geometry().topLeft())
            ratio = self._frozen_pixmap.devicePixelRatio()
            device_rect = QRect(
                round(local.x() * ratio), round(local.y() * ratio),
                round(local.width() * ratio), round(local.height() * ratio),
            )
            return qpixmap_to_pil(self._frozen_pixmap.copy(device_rect))

        # update() + processEvents(), not repaint() - see
        # _capture_clean_snapshot for why.
        self._suppress_all_for_capture = True
        self.update()
        QApplication.processEvents()
        try:
            return capture_region((rect.left(), rect.top(), rect.right() + 1, rect.bottom() + 1))
        finally:
            self._suppress_all_for_capture = False
            self.update()

    def _on_panel_change_name_clicked(self) -> None:
        if self._options_panel_key is not None:
            self._change_name(self._options_panel_key)

    def _on_panel_change_color_clicked(self) -> None:
        if self._options_panel_key is not None:
            self._change_color(self._options_panel_key)

    def _on_panel_set_hotkey_clicked(self) -> None:
        if self._options_panel_key is not None:
            self.hotkey_requested.emit(self._options_panel_key)

    def _on_panel_settings_clicked(self) -> None:
        if self._options_panel_key is not None:
            self.settings_requested.emit(self._options_panel_key)

    def _change_name(self, key: object) -> None:
        label, _rect, _color = self._boxes[key]
        new_name, accepted = QInputDialog.getText(self, "Change Name", "Area name:", text=label)
        self._raise_child_windows()
        if accepted:
            self._rename_box(key, new_name)

    def _rename_box(self, key: object, new_name: str) -> None:
        """The one place a box gets renamed, from the Change Name dialog or
        in-place editing. A blank name keeps the previous one."""
        new_name = new_name.strip()
        label, rect, color = self._boxes[key]
        if not new_name or new_name == label:
            return
        if self.name_check is not None and not self.name_check(key, new_name):
            return
        self._boxes[key] = (new_name, rect, color)
        self.name_change_requested.emit(key, new_name)
        self.update()

    @staticmethod
    def _label_rect(label: str, box_rect: QRect) -> QRect:
        """Where a box's name label sits: just above its top-left corner,
        in the same coordinates as box_rect."""
        metrics = QFontMetrics(LABEL_FONT)
        return QRect(
            box_rect.left(),
            box_rect.top() - metrics.height() - 4,
            metrics.horizontalAdvance(label) + 12,
            metrics.height() + 4,
        )

    def _label_at(self, pos: QPoint) -> object | None:
        for key, (label, rect, _color) in reversed(list(self._boxes.items())):
            if label and self._label_rect(label, rect).contains(pos):
                return key
        return None

    def _start_name_edit(self, key: object) -> None:
        self._finish_name_edit()
        self._close_options_panel()
        label, rect, _color = self._boxes[key]
        self._name_edit_key = key

        local = self._label_rect(label, rect).translated(-self.geometry().topLeft())
        # Wider than the label itself so there's room to type a longer name.
        self._name_editor.setGeometry(local.left(), local.top() - 2, max(local.width() + 60, 180), local.height() + 4)
        self._name_editor.setText(label)
        self._name_editor.selectAll()
        self._name_editor.show()
        self._name_editor.setFocus(Qt.FocusReason.MouseFocusReason)
        # Watches every click and key app-wide while editing, so a click
        # anywhere (including the toolbar's separate window) or Esc ends it.
        QApplication.instance().installEventFilter(self)

    def _finish_name_edit(self) -> None:
        if self._name_edit_key is None:
            return
        key = self._name_edit_key
        self._name_edit_key = None
        QApplication.instance().removeEventFilter(self)
        self._name_editor.hide()
        if key in self._boxes:
            self._rename_box(key, self._name_editor.text())
        self.setFocus(Qt.FocusReason.OtherFocusReason)

    def eventFilter(self, obj, event) -> bool:
        # Only installed while in-place editing is open. Widget-level events
        # only: the same click also arrives once on the native window
        # object, which would otherwise end editing on clicks inside the
        # text field itself.
        if self._name_edit_key is not None and isinstance(obj, QWidget):
            event_type = event.type()
            if event_type == QEvent.Type.KeyPress and obj is self._name_editor and event.key() == Qt.Key.Key_Escape:
                # Handled here so Escape ends editing instead of reaching
                # keyPressEvent and closing the whole editor.
                self._finish_name_edit()
                return True
            if event_type in (QEvent.Type.MouseButtonPress, QEvent.Type.MouseButtonDblClick) and obj is not self._name_editor:
                self._finish_name_edit()
                # A click on the canvas only ends editing (no accidental
                # drag or panel); a click on a toolbar button still works.
                return obj is self
        return super().eventFilter(obj, event)

    def mouseDoubleClickEvent(self, event: QMouseEvent) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            key = self._label_at(event.globalPosition().toPoint())
            if key is not None:
                self._start_name_edit(key)
                return
        super().mouseDoubleClickEvent(event)

    def _change_color(self, key: object) -> None:
        label, rect, current_color = self._boxes[key]
        chosen = choose_box_color(current_color, self)
        self._raise_child_windows()
        if chosen is not None:
            hex_color = chosen.name().upper()
            self.set_box_color(key, hex_color)
            self.color_change_requested.emit(key, hex_color)

    def set_box_color(self, key: object, hex_color: str) -> None:
        """Also called by the owner when the color is changed from outside
        the editor (an area's Settings panel) while the editor is open."""
        if key not in self._boxes:
            return
        label, rect, _color = self._boxes[key]
        self._boxes[key] = (label, rect, QColor(hex_color))
        self.update()

    def mousePressEvent(self, event: QMouseEvent) -> None:
        if event.button() == Qt.MouseButton.RightButton:
            label_key = self._label_at(event.globalPosition().toPoint())
            if label_key is not None:
                self._start_name_edit(label_key)
                return
            key = self._box_at(event.globalPosition().toPoint())
            if key is not None and key == self._options_panel_key:
                # Right-clicking the box the panel is already open for
                # toggles it closed again.
                self._close_options_panel()
            elif key is not None:
                self._open_options_panel(key)
            else:
                # Right-clicking empty space exits the editor, the same
                # quick way out as Done or Escape.
                self.close()
            return

        if event.button() != Qt.MouseButton.LeftButton:
            return

        # Any left-click closes the options panel if one is open - pressing
        # the box it belongs to, a different box, or empty space are all
        # "elsewhere" as far as the panel is concerned. Staying open is
        # reserved for the panel's own buttons, which never reach this
        # handler at all: Qt delivers a click on a child widget to that
        # child first, so this method simply never runs for those.
        self._close_options_panel()

        pos = event.globalPosition().toPoint()

        mode, key, corner = self._hit_test(pos)
        if mode is None:
            # Empty space: nothing to drag now that new boxes come from the Add Area button, not a freehand
            # drag. With the option on, it is a way out of the editor.
            if self.close_on_outside_click:
                self.close()
            return

        logging.info("Editor: drag start, mode=%s corner=%s pos=%s", mode, corner, pos)
        self._drag_mode = mode
        self._drag_key = key
        self._drag_corner = corner
        self._drag_origin = pos
        self._drag_start_rect = QRect(self._boxes[key][1])
        self._drag_rect = QRect(self._drag_start_rect)
        self._dirty = None
        pad = DRAG_REPAINT_MARGIN + (HOTKEY_OUTSIDE_PAD if self._hotkey_text(self._drag_key) else 0)  # A hotkey may sit outside.
        self._drag_painted_rect = self._drag_rect.adjusted(-pad, -pad, pad, pad)
        self._hold_timer.start()
        self.update()

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        if self._drag_mode is None:
            return

        pos = event.globalPosition().toPoint()
        if self._hold_timer.isActive() and (pos - self._drag_origin).manhattanLength() > HOLD_MOVE_TOLERANCE:
            self._hold_timer.stop()  # It is a drag, not a hold.

        if self._drag_mode == "move":
            self._drag_rect = self._drag_start_rect.translated(pos - self._drag_origin)
        elif self._drag_mode == "resize":
            rect = QRect(self._drag_start_rect)
            if self._drag_corner in ("top_left", "top_right"):
                rect.setTop(pos.y())
            else:
                rect.setBottom(pos.y())
            if self._drag_corner in ("top_left", "bottom_left"):
                rect.setLeft(pos.x())
            else:
                rect.setRight(pos.x())
            self._drag_rect = rect.normalized()

        self._set_box_rect(self._drag_key, self._drag_rect)
        self.box_moving.emit(self._drag_key, QRect(self._drag_rect))
        # Coalesce repaints instead of calling update() straight from every
        # single mouse-move: a real drag can fire dozens of these a second,
        # and each one was requesting an immediate repaint of a full-screen
        # translucent layered window - repeated rapid repaints of that kind
        # of window are a real, known source of native-level flakiness on
        # some Windows/GPU driver combinations. Not confirmed as the actual
        # cause of the access-violation crashes seen so far, but a legitimate
        # defensive change either way, not just a guess dressed up as one.
        # Only where the box was and where it is now (with room around it for its handles and its name) is painted again:
        # the window covers the whole desktop, and painting all of it for every small move is what made dragging slow.
        self._dirty = self._dirty.united(self._drag_painted_rect) if self._dirty is not None else self._drag_painted_rect
        self._drag_painted_rect = self._drag_rect.adjusted(-DRAG_REPAINT_MARGIN, -DRAG_REPAINT_MARGIN, DRAG_REPAINT_MARGIN, DRAG_REPAINT_MARGIN)
        self._dirty = self._dirty.united(self._drag_painted_rect)
        if not self._repaint_pending:
            self._repaint_pending = True
            QTimer.singleShot(0, self._do_repaint)

    def _do_repaint(self) -> None:
        self._repaint_pending = False
        dirty, self._dirty = self._dirty, None
        if dirty is None:
            self.update()
        else:
            self.update(dirty.translated(-self.geometry().topLeft()))

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        self._hold_timer.stop()
        if event.button() != Qt.MouseButton.LeftButton or self._drag_mode is None:
            return

        key = self._drag_key
        start_rect = self._drag_start_rect
        final_rect = self._drag_rect.normalized()
        big_enough = final_rect.width() > 2 and final_rect.height() > 2

        self._drag_mode = None
        self._drag_key = None
        self._drag_corner = None

        if big_enough:
            if final_rect != start_rect:
                self._undo_stack.append(_MoveEdit(key, start_rect, final_rect))
                self._redo_stack.clear()
                self._update_undo_redo_buttons()
            logging.info("Editor: drag end, key=%r final_rect=%s", key, final_rect)
            self.box_changed.emit(key, final_rect)
            logging.info("Editor: box_changed handled")
        else:
            # Degenerate resize (dragged down to nothing) - restore it.
            self._set_box_rect(key, start_rect)
            self.box_moving.emit(key, QRect(start_rect))

        self.update()

    def keyPressEvent(self, event) -> None:
        if event.key() == Qt.Key.Key_Escape:
            self.close()
        else:
            super().keyPressEvent(event)

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        origin = self.geometry().topLeft()

        if self._suppress_all_for_capture:
            # The window's translucent background stays fully clear.
            return

        if self._frozen_pixmap is not None:
            painter.drawPixmap(0, 0, self._frozen_pixmap)

        painter.fillRect(self.rect(), QColor(0, 0, 0, 100))

        if not self._suppress_boxes_for_capture:
            shown = {}
            for key, (label, rect, color) in self._boxes.items():
                shown[key] = (label, (self._drag_rect if key == self._drag_key else rect).translated(-origin), color)
            for key, (label, local_rect, color) in shown.items():
                self._draw_box(painter, local_rect, label, color, self._hotkey_text(key), self._obstacles(key, shown, origin))
                if key == self._flash_key and self._flash_on:
                    self._draw_flash(painter, local_rect)

        self._draw_border(painter)

    def flash_box(self, key: object, delay_ms: int = 0) -> None:
        """Makes a box light up white, once (over the box): it was just added, and this shows which one it is. With a
        delay it starts that long from now (so it is seen after the editor has come up)."""
        if delay_ms > 0:
            self._flash_waiting_key = key
            self._flash_delay_timer.start(delay_ms)
            return
        if key not in self._boxes:
            return
        self._flash_key = key
        self._flash_ticks = 0
        self._flash_on = True
        self._flash_timer.start()
        self.update()

    def _on_flash_tick(self) -> None:
        self._flash_ticks += 1
        self._flash_on = self._flash_ticks % 2 == 0
        if self._flash_ticks >= FLASH_TICKS:
            self._flash_timer.stop()
            self._flash_key = None
            self._flash_on = False
        self.update()

    @staticmethod
    def _draw_flash(painter: QPainter, local_rect: QRect) -> None:
        painter.save()
        painter.fillRect(local_rect, QColor(255, 255, 255, 140))
        painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.setPen(QPen(QColor(255, 255, 255), 6))
        painter.drawRect(local_rect.adjusted(-4, -4, 4, 4))
        painter.setPen(QPen(QColor(0, 0, 0), 2))
        painter.drawRect(local_rect.adjusted(-7, -7, 7, 7))
        painter.restore()

    def _hotkey_text(self, key: object) -> str:
        """A box's hotkey (as it is saved), or "" when it has none. It is drawn as key caps."""
        return (self.hotkey_of(key) if self.hotkey_of is not None else None) or ""

    def _obstacles(self, key: object, shown: dict, origin: QPoint) -> list[QRect]:
        """What a hotkey written outside a box must keep clear of: the other boxes, every box's name, and the toolbar and
        tabs (separate windows over this one)."""
        found = [rect for other, (_label, rect, _color) in shown.items() if other != key]
        found += [self._label_rect(label, rect) for _key, (label, rect, _color) in shown.items() if label]
        for window in (self._toolbar, self._tabs_island, self._options_panel):
            if window.isVisible():
                found.append(window.geometry().translated(-origin))
        return found

    def _draw_box(
        self, painter: QPainter, local_rect: QRect, label: str | None, color: QColor, hotkey: str = "", obstacles: list[QRect] = ()
    ) -> None:
        # Only the fill fades with the Transparency slider (a full-color fill,
        # not just an outline you can see straight through) for the "see
        # what's under here" purpose the slider is for. The outline and the resize
        # handles always stay fully opaque - you still need to be able to
        # see and grab them reliably to drag/resize a box no matter how
        # see-through its fill is currently set.
        box_fill = QColor(color)
        box_fill.setAlpha(int(255 * self._box_opacity))
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(box_fill)
        painter.drawRect(local_rect)

        outline_pen = QPen(QColor(0, 0, 0))
        outline_pen.setWidth(2)
        painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.setPen(outline_pen)
        painter.drawRect(local_rect)

        # Handles are always black-on-white regardless of the box's own
        # color, so they stay visible against any fill.
        handle_pen = QPen(QColor(255, 255, 255))
        handle_pen.setWidth(1)
        painter.setPen(handle_pen)
        painter.setBrush(QColor(0, 0, 0))
        for corner in _CORNERS:
            handle_center = _corner_point(local_rect, corner)
            handle_rect = QRect(0, 0, HANDLE_SIZE, HANDLE_SIZE)
            handle_rect.moveCenter(handle_center)
            painter.drawRect(handle_rect)
        painter.setBrush(Qt.BrushStyle.NoBrush)

        outside = self._draw_center_hint(painter, local_rect, hotkey)
        if outside:
            self._draw_hotkey_outside(painter, local_rect, hotkey, list(obstacles))

        if label:
            # The name label always stays fully legible regardless of the
            # Transparency slider - that control is for seeing through the
            # box itself (to line it up with what's underneath), not for
            # making the box's own name harder to read.
            painter.setFont(LABEL_FONT)
            label_rect = self._label_rect(label, local_rect)
            painter.fillRect(label_rect, LABEL_BACKGROUND)
            painter.setPen(LABEL_TEXT_COLOR)
            painter.drawText(label_rect, Qt.AlignmentFlag.AlignCenter, label)

    def _draw_center_hint(self, painter: QPainter, local_rect: QRect, hotkey: str = "") -> bool:
        """The hint in the middle of a box, and under it the box's hotkey. As the box shrinks: one line, then two lines,
        then faded once it's tight against the box's edges. With a hotkey, a box with room for only one of them shows the
        hotkey and not the hint. Returns True when not even the hotkey fits, so it is to be written outside the box."""
        metrics = QFontMetrics(LABEL_FONT)

        def block(text: str) -> QRect:
            lines = text.split("\n")
            return QRect(0, 0, max(metrics.horizontalAdvance(line) for line in lines) + 16, metrics.height() * len(lines) + 8)

        def keys_block(raw: str) -> QRect:
            return QRect(0, 0, caps_width(caps_of(raw) or [], CAPS_FONT) + 16, cap_height(CAPS_FONT) + 8)

        def fits(width: int, height: int) -> bool:
            return width <= local_rect.width() - 8 and height <= local_rect.height() - 8

        key_rect = keys_block(hotkey) if hotkey else None
        extra = key_rect.height() + HOTKEY_GAP if key_rect is not None else 0
        hint_rect, text = None, ""
        for candidate in (CENTER_HINT_TEXT, CENTER_HINT_TEXT_TWO_LINES):
            rect = block(candidate)
            width = max(rect.width(), key_rect.width() if key_rect is not None else 0)
            if fits(width, rect.height() + extra):
                hint_rect, text = rect, candidate
                break
        if hint_rect is None and key_rect is not None and fits(key_rect.width(), key_rect.height()):
            self._paint_keys(painter, key_rect, local_rect.center(), hotkey)  # The hotkey, in place of the hint.
            return False
        if hint_rect is None:
            return key_rect is not None

        total = hint_rect.height() + extra
        spare_x = (local_rect.width() - max(hint_rect.width(), key_rect.width() if key_rect is not None else 0)) // 2
        spare_y = (local_rect.height() - total) // 2
        tight = min(spare_x, spare_y) < CENTER_HINT_TIGHT_MARGIN
        top = local_rect.center().y() - total // 2
        self._paint_chip(painter, hint_rect, QPoint(local_rect.center().x(), top + hint_rect.height() // 2), text, faded=tight)
        if key_rect is not None:
            self._paint_keys(
                painter, key_rect, QPoint(local_rect.center().x(), top + hint_rect.height() + HOTKEY_GAP + key_rect.height() // 2), hotkey
            )
        return False

    @staticmethod
    def _paint_keys(painter: QPainter, rect: QRect, center: QPoint, hotkey: str) -> None:
        """A hotkey as key caps, on a dark chip so they show on any color."""
        rect = QRect(rect)
        rect.moveCenter(center)
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(CENTER_HINT_BACKGROUND)
        painter.drawRoundedRect(rect, 6, 6)
        painter.restore()
        paint_caps(painter, QRectF(rect), caps_of(hotkey) or [], CAPS_FONT, QColor(0, 0, 0))

    @staticmethod
    def _paint_chip(painter: QPainter, rect: QRect, center: QPoint, text: str, faded: bool) -> None:
        rect = QRect(rect)
        rect.moveCenter(center)
        painter.save()
        if faded:
            painter.setOpacity(0.5)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(CENTER_HINT_BACKGROUND)
        painter.drawRoundedRect(rect, 6, 6)
        painter.setFont(LABEL_FONT)
        painter.setPen(LABEL_TEXT_COLOR)
        painter.drawText(rect, Qt.AlignmentFlag.AlignCenter, text)
        painter.restore()

    def _draw_hotkey_outside(self, painter: QPainter, local_rect: QRect, hotkey: str, obstacles: list[QRect]) -> None:
        """Writes a box's hotkey next to it, for a box too small to hold it: under it, else above it (at the right, so
        its name at the left is not covered), else beside it, taking the first spot that is on the screen and free."""
        width, height = caps_width(caps_of(hotkey) or [], CAPS_FONT) + 16, cap_height(CAPS_FONT) + 8
        box = local_rect
        spots = (
            QRect(box.center().x() - width // 2, box.bottom() + HOTKEY_GAP, width, height),  # Under.
            QRect(box.right() - width, box.top() - height - HOTKEY_GAP, width, height),  # Above, at the right.
            QRect(box.right() + HOTKEY_GAP, box.center().y() - height // 2, width, height),  # Right of it.
            QRect(box.left() - width - HOTKEY_GAP, box.center().y() - height // 2, width, height),  # Left of it.
        )
        room = self.rect().adjusted(6, 6, -6, -6)
        chosen = next(
            (spot for spot in spots if room.contains(spot) and not any(spot.intersects(item.adjusted(-2, -2, 2, 2)) for item in obstacles)),
            spots[0],  # Nowhere is free: under the box, over whatever is there.
        )
        self._paint_keys(painter, QRect(0, 0, width, height), chosen.center(), hotkey)

    def _draw_border(self, painter: QPainter) -> None:
        rect = self.rect()
        painter.fillRect(0, 0, rect.width(), BORDER_WIDTH, BORDER_COLOR)
        painter.fillRect(0, rect.height() - BORDER_WIDTH, rect.width(), BORDER_WIDTH, BORDER_COLOR)
        painter.fillRect(0, 0, BORDER_WIDTH, rect.height(), BORDER_COLOR)
        painter.fillRect(rect.width() - BORDER_WIDTH, 0, BORDER_WIDTH, rect.height(), BORDER_COLOR)

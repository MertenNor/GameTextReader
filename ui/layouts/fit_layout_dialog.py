"""The window that asks how to fit a layout made for another screen to this computer. At the top are two pictures: the layout if
nothing is changed, and as the picked way would make it (the boxes glide there). Under them each way is a tile with its name and a few
words. Press a tile to pick it, then Use This. The way that suits most layouts (Scale to fit) is picked at first. A layout that spans
several screens has two more ways: use one of its screens, or use all of them, one on each of yours.
The work is in services/layouts/layout_service.py (FIT_MODES, FIT_MULTI and preview_fit)."""
from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QGuiApplication
from PySide6.QtWidgets import (
    QButtonGroup,
    QComboBox,
    QDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QRadioButton,
    QScrollArea,
    QVBoxLayout,
    QWidget,
)

from services.layouts import layout_service
from services.layouts.layout_service import FIT_MODES, FIT_MULTI, FIT_PICK, FIT_SAME, RECOMMENDED_FIT, LayoutSnapshot
from ui import screens
from ui.constants import SECONDARY_TEXT_STYLE
from ui.layouts.layout_sketch import LayoutSketch

AMBER = "color: #b26a00; font-size: 11px;"
TILE_WIDTH = 248
TILE_STYLE = (
    "QFrame#fitTile { background-color: #ffffff; border: 1px solid #b9c7d6; border-radius: 8px; }"
    'QFrame#fitTile[picked="true"] { border: 2px solid #1a5fb4; background-color: #eef4fb; }'
)


def this_computer_screens() -> list[tuple[int, int, int, int]]:
    """The screens of this computer as (x, y, width, height), left to right (the main one has its corner at 0, 0)."""
    found = []
    for screen in screens.screens_in_use():
        rect = screen.geometry()
        found.append((rect.x(), rect.y(), rect.width(), rect.height()))
    return sorted(found) or [(0, 0, 1920, 1080)]


def primary_screen_size() -> tuple[int, int]:
    size = QGuiApplication.primaryScreen().geometry().size()
    return size.width(), size.height()


def main_screen_index(screens_here: list[tuple[int, int, int, int]]) -> int:
    """The main screen among these, or the first of them when the main one is ignored."""
    return next((index for index, item in enumerate(screens_here) if item[:2] == (0, 0)), 0)


def matches_this_computer(screen: dict | None, screens_here: list[tuple[int, int, int, int]]) -> bool:
    """Whether a layout's screen is the screen (or the screens) of this computer: nothing to fit then."""
    if not screen:
        return True
    count = int(screen.get("screens", 1))
    if count <= 1:
        x, y = int(screen.get("x") or 0), int(screen.get("y") or 0)
        if (x, y, screen["width"], screen["height"]) in screens_here:  # Any of your screens, where it is.
            return True
        return (x, y) == (0, 0) and (screen["width"], screen["height"]) == primary_screen_size()
    if screen.get("monitors"):  # Each monitor is said: yours with the same numbers must be just like them.
        wanted = layout_service.monitor_rects(screen)
        return any(screens_here[first:first + count] == wanted for first in range(len(screens_here) - count + 1))
    # A layout for some screens fits when that many screens next to each other here (any of the places along the row, so a layout for two
    # screens fits a computer that has three) make up the same size, starting at the same place on the desktop.
    for first in range(len(screens_here) - count + 1):
        used = screens_here[first:first + count]
        left, top = min(item[0] for item in used), min(item[1] for item in used)
        if (
            screen["width"] == max(item[0] + item[2] for item in used) - left
            and screen["height"] == max(item[1] + item[3] for item in used) - top
            and int(screen.get("x", 0)) == left and int(screen.get("y", 0)) == top
        ):
            return True
    return False


def exact_run(screen: dict | None, screens_here: list[tuple[int, int, int, int]]) -> int | None:
    """For a layout that spans several screens: the first of your screens that begins a run of screens just like the layout's (the same
    sizes, and the same places next to each other, wherever they are on your desktop), or None. Nothing is resized for such a run, only moved."""
    count = int((screen or {}).get("screens", 1))
    if not screen or count < 2:
        return None
    wanted = layout_service.monitor_rects(screen)
    if len(wanted) != count:
        return None

    def relative(rects: list[tuple[int, int, int, int]]) -> list[tuple[int, int, int, int]]:
        left, top = min(item[0] for item in rects), min(item[1] for item in rects)
        return [(x - left, y - top, w, h) for x, y, w, h in rects]

    for first in range(len(screens_here) - count + 1):
        if relative(screens_here[first:first + count]) == relative(wanted):
            return first
    return None


def needs_resizing(screen: dict | None, screens_here: list[tuple[int, int, int, int]]) -> bool:
    """Whether a layout may need resizing for this computer: it is not made for its screens, and no run of them is just like the layout's."""
    return bool(screen) and not matches_this_computer(screen, screens_here) and exact_run(screen, screens_here) is None


def default_start(screen: dict | None, screens_here: list[tuple[int, int, int, int]]) -> int:
    """Which of your screens a layout for several screens starts on: the run that is just like it, else your main screen (moved back so all of
    its screens fit)."""
    found = exact_run(screen, screens_here)
    if found is not None:
        return found
    count = int((screen or {}).get("screens", 1))
    return min(main_screen_index(screens_here), max(len(screens_here) - count, 0))


def this_computer_words(screens_here: list[tuple[int, int, int, int]]) -> str:
    """The screens of this computer in words: all the screens in use together ("5760 x 1080, 3 screens"), or the one screen ("1920 x 1080")."""
    if len(screens_here) < 2:
        width, height = primary_screen_size()
        return f"{width} x {height}"
    left, top = min(item[0] for item in screens_here), min(item[1] for item in screens_here)
    width = max(item[0] + item[2] for item in screens_here) - left
    height = max(item[1] + item[3] for item in screens_here) - top
    return f"{width} x {height}, {len(screens_here)} screens"


class FitTile(QFrame):
    """One way of fitting: its name (a radio button, so the keyboard and a screen reader can pick it), what it does
    in words, and what would go wrong with it. Pressing anywhere on the tile picks it."""

    picked = Signal(str)

    def __init__(self, mode: str, name: str, words: str, recommended: bool, parent: QWidget) -> None:
        super().__init__(parent)
        self.mode = mode
        self.setObjectName("fitTile")
        self.setStyleSheet(TILE_STYLE)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.column = QVBoxLayout(self)
        self.column.setContentsMargins(8, 6, 8, 8)
        self.column.setSpacing(4)
        self.radio = QRadioButton(name, self)
        font = self.radio.font()
        font.setBold(True)
        self.radio.setFont(font)  # (A style sheet would hide the circle.)
        self.radio.setAccessibleDescription(words)
        self.radio.toggled.connect(lambda checked: checked and self.picked.emit(mode))
        top = QHBoxLayout()
        top.setContentsMargins(0, 0, 0, 0)
        top.setSpacing(6)
        top.addWidget(self.radio)
        if recommended:
            # In green, the green of "These match exactly": a radio button's own text can't have a color of its own.
            self.radio.setAccessibleName(f"{name} (recommended)")
            tag = QLabel("(recommended)", self)
            tag.setStyleSheet("color: #2e7d32; font-weight: bold; background: transparent;")
            tag.setAccessibleName("")
            top.addWidget(tag)
        top.addStretch()
        self.column.addLayout(top)
        self.words = QLabel(words, self)
        self.words.setWordWrap(True)
        self.words.setStyleSheet(SECONDARY_TEXT_STYLE + " background: transparent;")
        self.column.addWidget(self.words)
        self.warning = QLabel("", self)
        self.warning.setWordWrap(True)
        self.warning.setStyleSheet(AMBER + " background: transparent;")
        self.warning.hide()
        self.column.addWidget(self.warning)
        self.column.addStretch()

    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton and self.radio.isEnabled():
            self.radio.setChecked(True)
            self.radio.setFocus()

    def set_picked(self, picked: bool) -> None:
        self.setProperty("picked", picked)
        self.style().unpolish(self)
        self.style().polish(self)

    def show_result(self, found: layout_service.FitPreview) -> None:
        """Says what this way would leave out or put off the screen."""
        notes = _problems(found)
        self.warning.setText(notes)
        self.warning.setVisible(bool(notes))


def _problems(found: layout_service.FitPreview) -> str:
    notes = []
    if found.cut_off:
        notes.append(f"{len(found.cut_off)} box{'es' if len(found.cut_off) != 1 else ''} not wholly on your screen.")
    if found.not_placed:
        notes.append(f"{len(found.not_placed)} box{'es' if len(found.not_placed) != 1 else ''} not placed: they stay without a box.")
    return " ".join(notes)


class FitLayoutDialog(QDialog):
    """After Accepted: `mode` is the way that was picked, and `pick` and `target` go with FIT_PICK. Cancel: the layout is left as it is."""

    def __init__(
        self, parent: QWidget | None, snapshot: LayoutSnapshot, here: tuple[int, int], use_text: str = "Use This", can_restore: bool = False,
    ) -> None:
        """can_restore: the layout was fitted before, so there is a button that takes it back to how it was (`restored` is then True)."""
        super().__init__(parent)
        self.restored = False
        self.resize(1100, 600)
        self.mode = RECOMMENDED_FIT
        self.pick = 0
        self.target = 0
        self.start = 0  # Which of your screens "use all its screens" starts on.
        self._snapshot = snapshot
        self._here = here
        self.screens = this_computer_screens()
        self.setWindowTitle("Fit the Layout to Your Monitor" + ("s" if len(self.screens) > 1 else ""))
        made = layout_service.screen_size(snapshot) or here
        self._count = int((snapshot.screen or {}).get("screens", 1))
        self._start_box: QComboBox | None = None
        self.start = default_start(snapshot.screen, self.screens) if self._count > 1 else 0
        outer = QVBoxLayout(self)

        what = f"a screen of {made[0]} x {made[1]}" if self._count < 2 else f"{self._count} screens ({made[0]} x {made[1]} together)"
        yours = f"Yours is {here[0]} x {here[1]}." if len(self.screens) < 2 else f"You have {len(self.screens)} screens, the main one is {here[0]} x {here[1]}."
        # At the top, in the middle: two lines about the large picture under them (the layout at the size it was made, with your screens in red).
        intro = QLabel(f"This layout was made for {what}. {yours}", self)
        intro.setWordWrap(True)
        intro.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        outer.addWidget(intro)
        red = '<span style="color:#e30000; text-decoration: line-through; font-weight:bold;">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</span>'  # A short red line, like the ones in the pictures.
        one = len(self.screens) < 2
        legend = QLabel(f"The red {red} {'line is your monitor' if one else 'lines are your monitors'}.", self)
        legend.setTextFormat(Qt.TextFormat.RichText)
        legend.setAccessibleName(f"The red {'line is your monitor' if one else 'lines are your monitors'}.")
        legend.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        outer.addWidget(legend)
        # Side by side: the layout if nothing is changed, and as the picked way would make it.
        pictures = QHBoxLayout()
        pictures.setSpacing(14)
        made_pictures = []
        for title in ("If you keep it", "After fitting"):
            column = QVBoxLayout()
            heading = QLabel(title, self)
            heading.setStyleSheet("font-weight: bold; font-size: 14px;")
            heading.setAlignment(Qt.AlignmentFlag.AlignHCenter)
            column.addWidget(heading)
            sketch = LayoutSketch(220, self)
            column.addWidget(sketch)
            note = QLabel("", self)
            note.setWordWrap(True)
            note.setAlignment(Qt.AlignmentFlag.AlignHCenter)
            column.addWidget(note)
            pictures.addLayout(column, 1)
            made_pictures.append((sketch, note))
        (self._before, self._before_note), (self._after, self._after_note) = made_pictures
        self._fit_to: QComboBox | None = None  # Which of your screens, when there are several.
        self._after_shown = False  # The first drawing starts from where the boxes are now.
        outer.addLayout(pictures)
        if len(self.screens) > 1:
            row = QHBoxLayout()
            row.addStretch()
            label = QLabel("Fit to:", self)
            row.addWidget(label)
            self._fit_to = QComboBox(self)
            self._fit_to.setAccessibleName("Fit to which monitor")
            numbers = self._numbers_by_rect()
            for index, (x, y, width, height) in enumerate(self.screens):
                main = ", main" if (x, y) == (0, 0) else ""
                self._fit_to.addItem(f"Monitor {numbers.get((x, y, width, height), index + 1)}  ({width} x {height}{main})", index)
            self._fit_to.setCurrentIndex(main_screen_index(self.screens))
            label.setBuddy(self._fit_to)
            row.addWidget(self._fit_to)
            row.addStretch()
            outer.addLayout(row)

        pick_title = QLabel("Press the way you want it fitted, then Use This.", self)
        pick_title.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        outer.addWidget(pick_title)

        # Under it, in a row: each way. A row that is wider than the window (many ways, a narrow window) scrolls sideways.
        scroll = QScrollArea(self)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        scroll.setAccessibleName("The ways to fit the layout")
        body = QWidget()
        grid = QHBoxLayout(body)
        grid.setSpacing(10)
        grid.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft)
        scroll.setWidget(body)
        outer.addWidget(scroll)
        outer.addStretch()

        self._group = QButtonGroup(self)
        self._tiles: dict[str, FitTile] = {}
        # A layout for several screens: the ways made for that come first, and "one on each of yours" is the one suggested.
        modes = sorted(FIT_MULTI, key=lambda item: item[0] != FIT_SAME) + list(FIT_MODES) if self._count > 1 else list(FIT_MODES)
        recommended = FIT_SAME if self._count > 1 else RECOMMENDED_FIT
        self.mode = recommended
        for mode, name, words in modes:
            tile = FitTile(mode, name, words, mode == recommended, body)
            self._group.addButton(tile.radio)
            tile.picked.connect(self._select)
            self._tiles[mode] = tile
            tile.setFixedWidth(TILE_WIDTH)
            grid.addWidget(tile)
            if mode == FIT_PICK:
                self._add_pick_choices(tile)
            if mode == FIT_SAME and len(self.screens) < self._count:
                tile.words.setText(words + f" You have {len(self.screens)} screen{'s' if len(self.screens) != 1 else ''}, it has {self._count}.")
            elif mode == FIT_SAME:
                if len(self.screens) > self._count:
                    self._add_start_choice(tile)
                if exact_run(snapshot.screen, self.screens) is not None:
                    tile.words.setText(words + " These match exactly, nothing is resized.")
        grid.addStretch()
        self._scroll = scroll

        buttons = QHBoxLayout()
        buttons.addStretch()
        use = QPushButton(use_text, self)
        use.setDefault(True)
        use.clicked.connect(self.accept)
        buttons.addWidget(use)
        keep = QPushButton("Keep as It Is", self)
        keep.setAccessibleDescription("Leaves the layout as it is now")
        keep.clicked.connect(self.reject)
        buttons.addWidget(keep)
        if can_restore:
            back = QPushButton("Back to Original", self)
            back.setAccessibleDescription("Puts the layout back to how it was before it was fitted to your screen")
            back.clicked.connect(self._on_restore)
            buttons.addWidget(back)
        outer.addLayout(buttons)

        self._boxes_now = [tuple(area.region) for area in snapshot.areas if area.region and len(area.region) == 4]
        self._spots_now = [
            (x, y, right - x, bottom - y) for x, y, right, bottom in (
                tuple(item["region"]) for item in (snapshot.automations or {}).get("detection_areas", []) if item.get("region") and len(item["region"]) == 4
            )
        ]
        self._before.set_layout(snapshot.screen, self._boxes_now, self._spots_now)
        self._before.set_reference(self._your_screens(), self._screen_numbers())
        self._say_before()
        self.target = self._target_for(recommended)
        self._tiles[recommended].radio.setChecked(True)
        if self._fit_to is not None:
            self._fit_to.currentIndexChanged.connect(self._on_fit_to)
            self._fit_to.setEnabled(self.mode not in (FIT_PICK, FIT_SAME))
        self._redraw()
        self._tiles[recommended].radio.setFocus()

    def _target_for(self, mode: str) -> int:
        """Which of your screens a way fits to: its own choice for "use one of its screens", else the one in Fit to."""
        if mode == FIT_PICK:
            return int(self._target.currentData())
        if mode == FIT_SAME:
            return self.start
        return int(self._fit_to.currentData()) if self._fit_to is not None else main_screen_index(self.screens)

    def _on_fit_to(self) -> None:
        self.target = self._target_for(self.mode)
        self._redraw()

    def _preview(self, mode: str) -> layout_service.FitPreview:
        return layout_service.preview_fit(self._snapshot, self._here, mode, self.screens, self.pick, self._target_for(mode))

    def _say_before(self) -> None:
        """How many boxes are not wholly on one of your screens as the layout is now."""
        origin = self._snapshot.screen or {}
        x0, y0 = int(origin.get("x", 0)), int(origin.get("y", 0))
        yours = self._your_screens()
        outside = sum(
            not any(x - x0 >= left and y - y0 >= top and x - x0 + w <= left + width and y - y0 + h <= top + height for left, top, width, height in yours)
            for x, y, w, h in self._boxes_now + self._spots_now
        )
        self._set_note(self._before_note, f"{outside} box{'es' if outside != 1 else ''} not wholly on your screen." if outside else "")

    @staticmethod
    def _set_note(label: QLabel, problems: str) -> None:
        label.setText(problems or "All boxes are on your screen.")
        label.setStyleSheet("color: #b26a00;" if problems else "color: #2e7d32;")

    def _draw_after(self) -> None:
        found = self._preview(self.mode)
        # The picture takes places on the desktop, and the preview gives them from the corner of its screen.
        ox, oy = found.screen.get("x", 0), found.screen.get("y", 0)
        boxes, spots = ([(x + ox, y + oy, w, h) for x, y, w, h in group] for group in (found.boxes, found.detections))
        self._after.set_reference(*self._outlines_for(self.mode, found))
        start = (None, None)
        if not self._after_shown:
            made = self._snapshot.screen or {}
            dx, dy = ox - int(made.get("x", 0)), oy - int(made.get("y", 0))
            start = tuple([(x + dx, y + dy, w, h) for x, y, w, h in group] for group in (self._boxes_now, self._spots_now))
            self._after_shown = True
        self._after.glide_to(found.screen, boxes, spots, *start)
        self._set_note(self._after_note, _problems(found))

    def _on_restore(self) -> None:
        self.restored = True
        self.accept()

    def _your_screens(self) -> list[tuple[int, int, int, int]]:
        """Your screens where they are on your desktop, laid over the screen the layout was made for: your main screen's corner (0, 0) is the
        corner of that screen, and the others are around it (a layout that says where its own corner is, from a computer where the main screen
        was not the first, starts there)."""
        origin = self._snapshot.screen or {}
        x0, y0 = int(origin.get("x", 0)), int(origin.get("y", 0))
        return [(x - x0, y - y0, w, h) for x, y, w, h in self.screens]

    def _screen_numbers(self) -> list[str]:
        """The number of each of your screens, in the order of self.screens."""
        numbers = self._numbers_by_rect()
        return [numbers.get(rect, str(index + 1)) for index, rect in enumerate(self.screens)]

    def _add_pick_choices(self, tile: FitTile) -> None:
        """In the tile "use one of its screens": which of its screens, and which of yours."""
        row = QHBoxLayout()
        self._pick = QComboBox(tile)
        self._pick.setAccessibleName("Which of the layout's screens")
        for number in range(1, self._count + 1):
            self._pick.addItem(f"Its screen {number}", number - 1)
        self._pick.setCurrentIndex(min(1, self._count - 1))  # The middle of three.
        self._pick.currentIndexChanged.connect(self._changed)
        row.addWidget(self._pick)
        self._target = QComboBox(tile)
        self._target.setAccessibleName("Which of your screens")
        for index, (x, y, _w, _h) in enumerate(self.screens):
            self._target.addItem(f"your screen {index + 1}" + (" (main)" if (x, y) == (0, 0) else ""), index)
        self._target.setCurrentIndex(next((index for index, item in enumerate(self.screens) if item[:2] == (0, 0)), 0))
        self._target.currentIndexChanged.connect(self._changed)
        row.addWidget(self._target)
        tile.column.insertLayout(tile.column.count() - 1, row)
        self.pick, self.target = int(self._pick.currentData()), int(self._target.currentData())

    def _add_start_choice(self, tile: FitTile) -> None:
        """In the tile "use all its screens", when you have more screens than it: which of your screens it starts on."""
        row = QHBoxLayout()
        label = QLabel("Start on:", tile)
        row.addWidget(label)
        self._start_box = QComboBox(tile)
        self._start_box.setAccessibleName("Start on which of your monitors")
        numbers = self._screen_numbers()
        for first in range(len(self.screens) - self._count + 1):
            used = ", ".join(numbers[first:first + self._count])
            self._start_box.addItem(f"Your monitor {numbers[first]}  (uses {used})", first)
        self._start_box.setCurrentIndex(max(self._start_box.findData(self.start), 0))
        label.setBuddy(self._start_box)
        self._start_box.currentIndexChanged.connect(self._start_changed)
        row.addWidget(self._start_box, 1)
        tile.column.insertLayout(tile.column.count() - 1, row)

    def _start_changed(self) -> None:
        """Another start screen was chosen for "use all its screens": the tile is picked and the picture is drawn again."""
        self.start = int(self._start_box.currentData())
        self._tiles[FIT_SAME].radio.setChecked(True)
        self.mode = FIT_SAME
        self.target = self._target_for(FIT_SAME)
        self._redraw()

    def _changed(self) -> None:
        """Another screen was chosen for "use one of its screens": the tile is picked and the picture is drawn again."""
        self.pick = int(self._pick.currentData())
        self._tiles[FIT_PICK].radio.setChecked(True)
        self.target = self._target_for(FIT_PICK)  # Also when the tile was picked already.
        self._redraw()

    def _numbers_by_rect(self) -> dict[tuple[int, int, int, int], str]:
        """The number of each of your screens (the same as in Settings, Ignore Screens), by where the screen is."""
        return {(info.rect.x(), info.rect.y(), info.rect.width(), info.rect.height()): str(info.number) for info in screens.all_screens()}

    def _outlines_for(self, mode: str, found: layout_service.FitPreview) -> tuple[list[tuple[int, int, int, int]], list[str]]:
        """The screen(s) a picture is drawn on, as red lines with their numbers: your main screen for most ways, the one that was chosen for
        "use one of its screens", and each of your screens that is used for "use all of its screens"."""
        numbers = self._numbers_by_rect()
        if mode == FIT_SAME:
            first = min(self.start, max(len(self.screens) - self._count, 0))
            used = self.screens[first:first + self._count]
            ox, oy = found.screen.get("x", 0), found.screen.get("y", 0)
            return [(x - ox, y - oy, w, h) for x, y, w, h in used], [numbers.get(rect, "") for rect in used]
        rect = self.screens[min(self._target_for(mode), len(self.screens) - 1)]
        return [(0, 0, rect[2], rect[3])], [numbers.get(rect, "")]

    def _redraw(self) -> None:
        for mode, tile in self._tiles.items():
            tile.show_result(self._preview(mode))
        # The row is as tall as its tallest tile at its width (and the scroll bar under it, when there is one).
        self._scroll.setFixedHeight(max(tile.column.totalHeightForWidth(TILE_WIDTH) for tile in self._tiles.values()) + 32)
        self._draw_after()

    def _select(self, mode: str) -> None:
        self.mode = mode
        self.target = self._target_for(mode)
        if self._fit_to is not None:
            self._fit_to.setEnabled(mode not in (FIT_PICK, FIT_SAME))  # Those two say which screens themselves.
        for key, tile in self._tiles.items():
            tile.set_picked(key == mode)
        if self._after_shown:
            self._draw_after()

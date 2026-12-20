"""A step by step guide: a ring around the thing to press, and a bubble with a few words pointing at it. When what the step asks
for is done, the bubble moves on to the next thing, and Back and Next on it go through the steps by hand. It never presses anything and never changes tabs.

The bubble is a small window of its own, owned by the window it points into, so it can reach into pop-ups and full screen overlays
and hang outside a small window. It is left out of screen captures, so its words are never read as text on the screen."""
import sys
from collections.abc import Callable
from dataclasses import dataclass, field

from PySide6.QtCore import QObject, QPoint, QRect, QRectF, QTimer, Qt, Signal
from PySide6.QtGui import (
    QAccessible, QAccessibleAnnouncementEvent, QColor, QGuiApplication, QKeySequence, QPainter, QPainterPath, QPen, QRegion, QShortcut,
    QTransform,
)
from PySide6.QtWidgets import QApplication, QHBoxLayout, QLabel, QPushButton, QScrollArea, QVBoxLayout, QWidget
from shiboken6 import isValid

BUBBLE_COLOR = "#1f4f9e"
RING_COLOR = "#e0a526"
BUBBLE_WIDTH = 270
ARROW = 10  # How far the arrow sticks out of the bubble. This much is left free on every side of the box.
INSIDE_TOP = 140  # A bubble inside an overlay sits this far down, under what the overlay has at its top.
GUIDE_KEYS = "Ctrl+G"  # Moves the keyboard to the bubble's buttons.
_WDA_EXCLUDEFROMCAPTURE = 0x00000011


@dataclass
class Spot:
    """Where a step points."""
    widget: QWidget
    rect: QRect | None = None  # A part of the widget; None for all of it.
    side: str = "below"  # "below", "above", "right" of the spot, or "inside" the widget (no ring, no arrow).
    words: str = ""  # Said in place of the step's words, when something else has to be done first.


@dataclass
class GuideStep:
    words: str
    target: Callable[[], Spot | None]  # Asked each time: rows and panels are made again while the guide is up.
    done: Callable[[], bool] = lambda: False
    enter: Callable[[], None] | None = None  # Run when the step begins, to note how things were.
    button: str = ""  # The text of the button that goes on, in place of "Next".
    extra: list[tuple[str, Callable[[], None]]] = field(default_factory=list)  # More buttons.
    last: bool = False  # The closing words: no step number and no End Guide.
    # True when what the step asks for is set before it begins. It is then shown all the same, says so, and waits for Next.
    already: Callable[[], bool] = lambda: False


class _Ring(QWidget):
    def __init__(self, parent: QWidget) -> None:
        super().__init__(parent)
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)  # Presses go to what is under it.

    def paintEvent(self, _event) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setPen(QPen(QColor(RING_COLOR), 3))
        painter.drawRoundedRect(QRectF(self.rect()).adjusted(1.5, 1.5, -1.5, -1.5), 7, 7)


def flash(widget: QWidget, ms: int = 1500) -> None:
    """A ring around a control for a moment, to show where it is. It is scrolled into view first."""
    parent = widget.parentWidget()
    while parent is not None:
        if isinstance(parent, QScrollArea):
            parent.ensureWidgetVisible(widget, 0, 80)
        parent = parent.parentWidget()
    ring = _Ring(widget.parentWidget())  # Beside the control, so it stays on it when the page is scrolled.
    ring.setGeometry(widget.geometry().adjusted(-5, -5, 5, 5))
    ring.show()
    ring.raise_()
    QTimer.singleShot(ms, ring, ring.deleteLater)


class _Bubble(QWidget):
    skipped = Signal()

    def __init__(self, parent: QWidget) -> None:
        flags = Qt.WindowType.Tool | Qt.WindowType.FramelessWindowHint
        if parent.windowFlags() & Qt.WindowType.WindowStaysOnTopHint:
            flags |= Qt.WindowType.WindowStaysOnTopHint
        super().__init__(parent, flags)
        self.setWindowTitle("Guide")
        self.setAttribute(Qt.WidgetAttribute.WA_ShowWithoutActivating)  # The keyboard stays where the person is working.
        self.arrow = ""  # "up", "down", "left" or "" for none: the side the arrow is on.
        self.arrow_at = 30
        self.setFixedWidth(BUBBLE_WIDTH)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(ARROW + 14, ARROW + 10, ARROW + 14, ARROW + 10)
        self.count = QLabel(self)
        self.count.setStyleSheet("background: transparent; color: #cfe0ff; font-size: 11px; font-weight: bold;")
        layout.addWidget(self.count)
        self.words = QLabel(self)
        self.words.setWordWrap(True)
        self.words.setStyleSheet("background: transparent; color: #ffffff; font-size: 14px; font-weight: bold;")
        layout.addWidget(self.words)
        self.buttons = QHBoxLayout()
        self.buttons.addStretch()
        layout.addLayout(self.buttons)

    def add_button(self, text: str, pressed: Callable[[], None], main: bool = False) -> QPushButton:
        button = QPushButton(text, self)
        look = ("background: #ffffff; color: #1f4f9e; font-weight: bold;" if main else "background: transparent; color: #cfe0ff;")
        button.setStyleSheet(
            f"QPushButton {{ {look} border: 1px solid #7fa3da; border-radius: 3px; padding: 2px 10px; }}"
            f"QPushButton:hover {{ background: {'#e4eeff' if main else '#2c62bb'}; }} QPushButton:focus {{ border: 2px solid #e0a526; }}")
        button.setAutoDefault(True)
        button.clicked.connect(pressed)
        self.buttons.addWidget(button)
        return button

    def outline(self) -> QPainterPath:
        width, height = self.width(), self.height()
        path = QPainterPath()
        path.addRoundedRect(QRectF(ARROW, ARROW, width - 2 * ARROW, height - 2 * ARROW), 8, 8)
        at = self.arrow_at
        points = {
            "up": ((at - ARROW, ARROW + 1), (at, 0), (at + ARROW, ARROW + 1)),
            "down": ((at - ARROW, height - ARROW - 1), (at, height), (at + ARROW, height - ARROW - 1)),
            "left": ((ARROW + 1, at - ARROW), (0, at), (ARROW + 1, at + ARROW)),
        }.get(self.arrow)
        if points:
            arrow = QPainterPath()
            arrow.moveTo(*points[0])
            arrow.lineTo(*points[1])
            arrow.lineTo(*points[2])
            arrow.closeSubpath()
            path = path.united(arrow)
        return path

    def shape(self) -> None:
        """Cuts the window to the bubble's outline. (Not a see-through window: that one can't be left out of screen captures.)"""
        self.setMask(QRegion(self.outline().toFillPolygon(QTransform()).toPolygon()))
        self.update()

    def showEvent(self, event) -> None:
        super().showEvent(event)
        if sys.platform == "win32":
            import ctypes

            ctypes.windll.user32.SetWindowDisplayAffinity(int(self.winId()), _WDA_EXCLUDEFROMCAPTURE)

    def paintEvent(self, _event) -> None:
        QPainter(self).fillRect(self.rect(), QColor(BUBBLE_COLOR))

    def keyPressEvent(self, event) -> None:
        if event.key() == Qt.Key.Key_Escape:
            self.skipped.emit()
        else:
            super().keyPressEvent(event)


class CoachMarks(QObject):
    finished = Signal()
    said = Signal(str)  # The words that just came up: each once, not again when the bubble only moves.

    def __init__(self, window: QWidget, steps: list[GuideStep]) -> None:
        """window: the program's main window."""
        super().__init__(window)
        self._window = window
        # What the step asks for may move the guide on. After Back or Next by hand, a step that is done already stays until it
        # has been undone and done again, so the guide never runs on past what the person went to.
        self._armed = True
        self._steps = steps
        self._index = -1
        self._ring: _Ring | None = None
        self._bubble: _Bubble | None = None
        self._kept = False  # This step's thing was set before it began: it waits for Next.
        self._shown = ""  # The words that are up now.
        self._said = ""
        self._scrolled: set[int] = set()  # The things that were scrolled to in this step: once each.
        self._keys = QShortcut(QKeySequence(GUIDE_KEYS), window, activated=self._focus_bubble, context=Qt.ShortcutContext.ApplicationShortcut)
        # What is pointed at moves (resizing, sliding panels, lists made again), so it is followed.
        self._timer = QTimer(self)
        self._timer.timeout.connect(self._follow)
        self._begin(0)
        self._timer.start(50)  # The first words come on the first tick, when the caller listens.

    def close(self) -> None:
        if not self._timer.isActive():
            return
        self._timer.stop()
        self._keys.setEnabled(False)
        self._drop()
        self.finished.emit()
        self.deleteLater()

    def _begin(self, index: int, by_hand: bool = False) -> None:
        self._index = index
        self._armed = not by_hand
        self._shown = self._said = ""
        self._scrolled = set()
        self._drop()  # The buttons differ from step to step.
        if self._steps[index].enter is not None:
            self._steps[index].enter()
        self._kept = self._steps[index].already()

    def _advance(self, by_hand: bool = False) -> None:
        if self._index + 1 >= len(self._steps):
            self.close()
            return
        self._begin(self._index + 1, by_hand)

    def _go_back(self) -> None:
        self._begin(self._index - 1, by_hand=True)

    def _drop(self) -> None:
        for widget in (self._ring, self._bubble):
            if widget is not None and isValid(widget):  # (It is gone already when the window it was in is gone.)
                widget.hide()
                widget.deleteLater()
        self._ring = self._bubble = None

    def _hide(self) -> None:
        for widget in (self._ring, self._bubble):
            if widget is not None and isValid(widget):
                widget.hide()

    def _focus_bubble(self) -> None:
        bubble = self._bubble
        if bubble is None or not isValid(bubble) or not bubble.isVisible():
            return
        bubble.activateWindow()
        buttons = bubble.findChildren(QPushButton)
        if buttons:
            onward = next((button for button in buttons if button.objectName() == "onward"), buttons[0])
            onward.setFocus(Qt.FocusReason.ShortcutFocusReason)

    def _follow(self) -> None:
        if not self._steps[self._index].done():
            self._armed = True
        elif self._armed and not self._kept:
            self._advance()
            return
        step = self._steps[self._index]
        spot = step.target()
        if spot is None or not isValid(spot.widget) or not spot.widget.isVisible():
            # Nothing to point at (gone on by hand past what makes it): in the window itself, so Back and Next stay within reach.
            spot = Spot(self._window.centralWidget(), side="inside")
            if not spot.widget.isVisible():
                self._hide()
                return
        window = spot.widget.window()
        modal = QApplication.activeModalWidget()
        if window.isMinimized() or (modal is not None and modal is not window and modal is not self._bubble):
            self._hide()  # A pop-up is up that the step is not about.
            return
        self._scroll_to(spot.widget)
        self._place(step, spot, window)

    def _scroll_to(self, widget: QWidget) -> None:
        if id(widget) in self._scrolled:
            return
        self._scrolled.add(id(widget))
        parent = widget.parentWidget()
        while parent is not None:
            if isinstance(parent, QScrollArea):
                parent.ensureWidgetVisible(widget, 0, 140)
            parent = parent.parentWidget()

    def _make(self, step: GuideStep, window: QWidget) -> None:
        self._drop()
        self._shown = ""
        self._ring = _Ring(window)
        bubble = self._bubble = _Bubble(window)
        bubble.skipped.connect(self.close)
        if self._index > 0:
            bubble.add_button("Back", self._go_back)
        for text, pressed in step.extra:
            bubble.add_button(text, pressed, main=True)
        bubble.add_button(step.button or "Next", lambda: self._advance(by_hand=True), main=True).setObjectName("onward")
        if not step.last:
            bubble.add_button("End Guide", self.close)

    def _place(self, step: GuideStep, spot: Spot, window: QWidget) -> None:
        if self._bubble is None or not isValid(self._bubble) or self._bubble.parentWidget() is not window:
            self._make(step, window)
        bubble, ring = self._bubble, self._ring
        words = spot.words or (step.words + (" It is set already, so click Next." if self._kept else ""))
        count = "" if step.last else f"Step {self._index + 1} of {sum(1 for each in self._steps if not each.last)}"
        new = words != self._shown
        if new:
            self._shown = words
            bubble.count.setText(count)
            bubble.count.setVisible(bool(count))
            bubble.words.setText(words)
            bubble.setAccessibleName(f"{count}. {words}" if count else words)
            # As tall as the words need when wrapped at this width (adjustSize cuts off the last line of longer ones).
            bubble.layout().activate()
            bubble.setFixedHeight(bubble.layout().totalHeightForWidth(BUBBLE_WIDTH))

        part = spot.rect if spot.rect is not None else spot.widget.rect()
        target = QRect(spot.widget.mapToGlobal(part.topLeft()), part.size())
        screen = QGuiApplication.screenAt(target.center()) or spot.widget.screen()
        width, height = bubble.width(), bubble.height()
        side = spot.side
        if side == "inside":
            main = QGuiApplication.primaryScreen().geometry().intersected(target)
            area = main if not main.isEmpty() else target
            x, y = area.center().x() - width // 2, area.top() + min(INSIDE_TOP, max(0, area.height() - height) // 2)
            bubble.arrow = ""
        else:
            bounds = screen.availableGeometry()
            if side == "below" and target.bottom() + 5 + height > bounds.bottom():
                side = "above"
            if side == "right":
                x, y = target.right() + 6, target.center().y() - height // 2
                bubble.arrow = "left"
            else:
                x = target.center().x() - width // 2
                y = target.bottom() + 6 if side == "below" else target.top() - 6 - height
                bubble.arrow = "up" if side == "below" else "down"
            x = max(bounds.left() + 2, min(x, bounds.right() - width - 2))
            y = max(bounds.top() + 2, min(y, bounds.bottom() - height - 2))
            along, length = (target.center().y() - y, height) if side == "right" else (target.center().x() - x, width)
            bubble.arrow_at = max(ARROW + 16, min(along, length - ARROW - 16))

        if spot.side == "inside":
            ring.hide()
        else:
            ring.setGeometry(QRect(spot.widget.mapTo(window, part.topLeft()), part.size()).adjusted(-5, -5, 5, 5))
            ring.show()
            ring.raise_()
        if new or bubble.pos() != QPoint(x, y) or not bubble.isVisible():
            bubble.shape()
            bubble.move(x, y)
            bubble.show()
            bubble.raise_()
        if new and words != self._said:
            self._said = words
            self.said.emit(words)
            hint = f" Press {GUIDE_KEYS} for the guide's buttons." if step.button or step.extra or self._kept or self._index == 0 else ""
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(spot.widget, (f"{count}. " if count else "") + words + hint))

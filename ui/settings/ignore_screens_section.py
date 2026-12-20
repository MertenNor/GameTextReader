"""The Ignore Screens part of Settings: a small picture of the screens of this computer, and a tick for each one. A screen that is not
ticked is left out by GameTextReader. Pressing a screen in the picture does the same as its tick (the ticks are what a screen reader
and the keyboard use)."""
from PySide6.QtCore import QRectF, Qt, Signal
from PySide6.QtGui import QColor, QFont, QPainter, QPen
from PySide6.QtWidgets import QCheckBox, QFrame, QHBoxLayout, QLabel, QPushButton, QVBoxLayout, QWidget

from ui import screens
from ui.constants import SECONDARY_TEXT_STYLE

USED_FILL = QColor("#c9ddf5")
USED_LINE = QColor("#1a5fb4")
IGNORED_FILL = QColor("#e7e7e7")
IGNORED_LINE = QColor("#9a9a9a")
PICTURE_HEIGHT = 120


class ScreensPicture(QWidget):
    """The screens drawn where they are, each with its number. Used ones are blue, ignored ones grey with a line through them."""

    toggled = Signal(str)  # The name of the screen that was pressed.

    def __init__(self, parent: QWidget) -> None:
        super().__init__(parent)
        self.setFixedHeight(PICTURE_HEIGHT)
        self._screens: list[screens.ScreenInfo] = []
        self._ignored: set[str] = set()
        self._targets: list[tuple[QRectF, str]] = []
        self.setAttribute(Qt.WidgetAttribute.WA_Hover, True)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFocusPolicy(Qt.FocusPolicy.NoFocus)  # The ticks under it are what the keyboard uses.
        self.setAccessibleName("Your screens")

    def show_screens(self, found: list[screens.ScreenInfo], ignored: set[str]) -> None:
        self._screens, self._ignored = found, set(ignored)
        self.update()

    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            for target, name in self._targets:
                if target.contains(event.position()):
                    self.toggled.emit(name)
                    return

    def paintEvent(self, _event) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        self._targets = []
        if not self._screens:
            return
        everything = self._screens[0].rect
        for info in self._screens[1:]:
            everything = everything.united(info.rect)
        room = QRectF(self.rect()).adjusted(4, 4, -4, -4)
        scale = min(room.width() / everything.width(), room.height() / everything.height())
        left = room.left() + (room.width() - everything.width() * scale) / 2
        top = room.top() + (room.height() - everything.height() * scale) / 2
        font = QFont(self.font())
        font.setBold(True)
        font.setPointSize(11)
        painter.setFont(font)
        for info in self._screens:
            target = QRectF(
                left + (info.rect.x() - everything.x()) * scale, top + (info.rect.y() - everything.y()) * scale,
                info.rect.width() * scale, info.rect.height() * scale,
            )
            ignored = info.id in self._ignored
            painter.setBrush(IGNORED_FILL if ignored else USED_FILL)
            painter.setPen(QPen(IGNORED_LINE if ignored else USED_LINE, 2))
            painter.drawRect(target)
            if ignored:
                painter.setPen(QPen(IGNORED_LINE, 1))
                painter.drawLine(target.topLeft(), target.bottomRight())
                painter.drawLine(target.topRight(), target.bottomLeft())
            painter.setPen(QPen(QColor("#555555") if ignored else QColor("#0b2e5a")))
            painter.drawText(target, Qt.AlignmentFlag.AlignCenter, str(info.number) + (" (main)" if info.main else ""))
            self._targets.append((target, info.id))


class IgnoreScreensSection(QWidget):
    """The picture, the explanation and a tick for each screen."""

    changed = Signal(list)  # The names of the screens that are ignored now.
    acknowledged = Signal()  # "Looks Right" was pressed: the screens as they are now are the ones to expect.

    def __init__(self, parent: QWidget) -> None:
        super().__init__(parent)
        self._ignored: set[str] = set()
        self._boxes: dict[str, QCheckBox] = {}
        column = QVBoxLayout(self)
        column.setContentsMargins(0, 0, 0, 0)
        column.setSpacing(6)
        # Shown in yellow when the screens are not the ones there were before.
        self._notice = QFrame(self)
        self._notice.setStyleSheet("QFrame { background-color: #fff3c4; border: 1px solid #e0b400; border-radius: 6px; } QLabel { border: none; background: transparent; }")
        notice_row = QHBoxLayout(self._notice)
        notice_row.setContentsMargins(10, 6, 10, 6)
        self._notice_text = QLabel("", self._notice)
        self._notice_text.setWordWrap(True)
        notice_row.addWidget(self._notice_text, 1)
        looks_right = QPushButton("Looks Right", self._notice)
        looks_right.setAccessibleDescription("These are the screens you expect. The yellow note goes away")
        looks_right.clicked.connect(self.acknowledged)
        notice_row.addWidget(looks_right)
        self._notice.hide()
        column.addWidget(self._notice)
        explain = QLabel("Untick a screen to leave it out of GameTextReader. Boxes already on it are kept.", self)
        explain.setWordWrap(True)
        explain.setStyleSheet(SECONDARY_TEXT_STYLE)
        column.addWidget(explain)
        self._picture = ScreensPicture(self)
        self._picture.toggled.connect(self._press)
        column.addWidget(self._picture)
        # Above the ticks: the size of all the screens that are used together, as it is now.
        self._total = QLabel("", self)
        self._total.setStyleSheet("font-weight: bold;")
        column.addWidget(self._total)
        self._list = QVBoxLayout()
        self._list.setSpacing(2)
        column.addLayout(self._list)
        self.refresh()

    def show_change(self, words: str) -> None:
        """Says in yellow that the screens are not the ones there were ("" takes the note away)."""
        self._notice_text.setText(f"Your screens changed. {words}" if words else "")
        self._notice.setVisible(bool(words))
        self._notice.setAccessibleName(f"Your screens changed. {words}" if words else "")

    def set_ignored(self, ids: list[str]) -> None:
        """Shows which screens are ignored (without telling anyone it changed)."""
        self._ignored = {str(item) for item in ids}
        self.refresh()

    def ignored(self) -> list[str]:
        return sorted(self._ignored)

    def refresh(self) -> None:
        """Draws the screens that are connected now."""
        found = screens.all_screens()
        for box in self._boxes.values():
            self._list.removeWidget(box)
            box.hide()
            box.deleteLater()
        self._boxes = {}
        for info in found:
            box = QCheckBox(f"Screen {info.number}" + (" (main)" if info.main else "") + f", {info.rect.width()} x {info.rect.height()}", self)
            box.setChecked(info.id not in self._ignored)
            box.setAccessibleDescription("Ticked: GameTextReader uses this screen. Not ticked: it is left out")
            box.toggled.connect(lambda checked, name=info.id: self._set(name, checked))
            self._list.addWidget(box)
            self._boxes[info.id] = box
        self._found = found
        self._sync()

    def _sync(self) -> None:
        """The picture, and the last screen that is used cannot be left out."""
        self._picture.show_screens(self._found, self._ignored)
        used = [name for name in self._boxes if name not in self._ignored]
        for name, box in self._boxes.items():
            box.setEnabled(not (len(used) == 1 and name == used[0]))
        in_use = [info.rect for info in self._found if info.id not in self._ignored]
        if in_use:
            everything = in_use[0]
            for rect in in_use[1:]:
                everything = everything.united(rect)
            self._total.setText(
                f"Total resolution: {everything.width()} x {everything.height()}" + (f", {len(in_use)} screens" if len(in_use) > 1 else "")
            )
        else:
            self._total.setText("")
        self._picture.setAccessibleDescription(
            ", ".join(f"screen {info.number} {'ignored' if info.id in self._ignored else 'used'}" for info in self._found)
        )

    def _set(self, name: str, used: bool) -> None:
        if used:
            self._ignored.discard(name)
        else:
            self._ignored.add(name)
        self._sync()
        self.changed.emit(self.ignored())

    def _press(self, name: str) -> None:
        box = self._boxes.get(name)
        if box is not None and box.isEnabled():
            box.setChecked(not box.isChecked())

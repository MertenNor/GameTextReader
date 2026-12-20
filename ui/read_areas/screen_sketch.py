"""A small grey sketch of the screens with the Read Area boxes on it, so it is easy to see about where the picked box is.
The picked box has its own color and the others are grey. It is outlined in yellow when part of it is outside every screen (a monitor that is gone, or a changed layout of
monitors). The sketch only draws what it is given."""
from PySide6.QtCore import QEvent, QPointF, QRect, QRectF, Qt, Signal
from PySide6.QtGui import QColor, QGuiApplication, QPainter, QPen, QRegion
from PySide6.QtWidgets import QToolTip, QWidget

from ui import screens

SCREEN_FILL = QColor("#d6dde6")
SCREEN_LINE = QColor("#7d8793")
BOX_COLOR = QColor("#ff0033")
OTHER_BOX_COLOR = QColor("#8a8f96")
OUTSIDE_COLOR = QColor("#e0b400")
SKETCH_HEIGHT = 130


def screen_rects() -> list[QRect]:
    """The area of each connected screen, in the same coordinates as a Read Area's box."""
    return screens.rects_in_use()


def is_outside_screens(box: QRect) -> bool:
    """Whether any part of the box is outside every screen."""
    if box.isNull() or not box.isValid():
        return False
    region = QRegion(box)
    for rect in screen_rects():
        region = region.subtracted(QRegion(rect))
    return not region.isEmpty()


def moved_into_screen(box: QRect) -> QRect:
    """The box moved (and made smaller if it has to be) so it lies inside the screen it overlaps most, or the main
    screen when it overlaps none."""
    rects = screen_rects()
    primary = QGuiApplication.primaryScreen()
    target = primary.geometry() if primary is not None else (rects[0] if rects else QRect(0, 0, 1920, 1080))
    best = 0
    for rect in rects:
        overlap = rect.intersected(box)
        area = max(overlap.width(), 0) * max(overlap.height(), 0)
        if area > best:
            best, target = area, rect
    width, height = min(box.width(), target.width()), min(box.height(), target.height())
    x = min(max(box.x(), target.left()), target.right() - width + 1)
    y = min(max(box.y(), target.top()), target.bottom() - height + 1)
    return QRect(x, y, width, height)


class ScreenSketch(QWidget):
    # The sketch was clicked.
    clicked = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        # Where each drawn screen is on the widget, as of the last paint (only a click on one of them counts).
        self._screen_targets: list[QRectF] = []
        self.setMouseTracking(True)
        self._box: QRect | None = None
        self._others: list[QRect] = []
        self._color = BOX_COLOR
        self._only_with_areas = True
        self.setMinimumHeight(SKETCH_HEIGHT)
        self.setMaximumHeight(SKETCH_HEIGHT)
        self.setAccessibleName("Where the box is on the screen")

    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton and self._over_screen(event.position()):
            self.clicked.emit()

    def event(self, event) -> bool:
        # A hint over a screen, where a click opens the editor.
        if event.type() == QEvent.Type.ToolTip:
            if self._over_screen(QPointF(event.pos())):
                QToolTip.showText(event.globalPos(), "Open Area Editor", self)
            else:
                QToolTip.hideText()
            return True
        return super().event(event)

    def mouseMoveEvent(self, event) -> None:
        self.setCursor(Qt.CursorShape.PointingHandCursor if self._over_screen(event.position()) else Qt.CursorShape.ArrowCursor)

    def _over_screen(self, position) -> bool:
        return any(target.contains(position) for target in self._screen_targets)

    def set_only_with_areas(self, only: bool) -> None:
        """Whether a screen with no box on it is left out of the sketch."""
        self._only_with_areas = only
        self.update()

    def show_box(self, box: QRect | None, label: str, color: str = "", others: list[QRect] | None = None) -> None:
        """box is the picked area's, in `color`; others are the boxes of the other areas, drawn in grey."""
        self._box, self._others = box, list(others or [])
        self._color = QColor(color) if color and QColor(color).isValid() else BOX_COLOR
        if box is None:
            self.setAccessibleDescription("This area has no box yet")
        else:
            where = "partly outside every screen" if is_outside_screens(box) else "on the screen"
            self.setAccessibleDescription(f"{label}: {box.width()} by {box.height()} pixels, {where}")
        self.update()

    def _shown_screens(self) -> list[QRect]:
        screens = screen_rects()
        if not self._only_with_areas:
            return screens
        boxes = self._others + ([self._box] if self._box is not None else [])
        with_boxes = [rect for rect in screens if any(rect.intersects(box) for box in boxes)]
        return with_boxes or screens

    def paintEvent(self, _event) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.fillRect(self.rect(), QColor("#ffffff"))
        screens = self._shown_screens()
        everything = QRect()
        for rect in screens:
            everything = everything.united(rect)
        for box in self._others + ([self._box] if self._box is not None else []):
            everything = everything.united(box)
        if everything.isEmpty():
            return
        margin = 6
        room = QRectF(self.rect()).adjusted(margin, margin, -margin, -margin)
        scale = min(room.width() / everything.width(), room.height() / everything.height())
        offset_x = room.left() + (room.width() - everything.width() * scale) / 2
        offset_y = room.top() + (room.height() - everything.height() * scale) / 2

        def mapped(rect: QRect) -> QRectF:
            return QRectF(
                offset_x + (rect.x() - everything.x()) * scale,
                offset_y + (rect.y() - everything.y()) * scale,
                rect.width() * scale,
                rect.height() * scale,
            )

        painter.setPen(QPen(SCREEN_LINE, 1))
        painter.setBrush(SCREEN_FILL)
        all_screens = screen_rects()
        self._screen_targets = []
        for rect in screens:
            target = mapped(rect)
            self._screen_targets.append(target)
            painter.drawRect(target)
            painter.setPen(QPen(SCREEN_LINE))
            painter.drawText(
                target.adjusted(4, 2, -4, -2),
                Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft,
                str(all_screens.index(rect) + 1),
            )
            painter.setPen(QPen(SCREEN_LINE, 1))
        grey_fill = QColor(OTHER_BOX_COLOR)
        grey_fill.setAlpha(60)
        painter.setBrush(grey_fill)
        painter.setPen(QPen(OTHER_BOX_COLOR, 1))
        for box in self._others:
            painter.drawRect(mapped(box))
        if self._box is not None:
            outside = is_outside_screens(self._box)
            color = OUTSIDE_COLOR if outside else self._color
            fill = QColor(color)
            fill.setAlpha(50)
            painter.setBrush(fill)
            painter.setPen(QPen(color, 3 if outside else 2))
            painter.drawRect(mapped(self._box))

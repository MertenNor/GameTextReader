"""A small picture of a layout: the screen it was made for, drawn to scale, with its boxes on it. It only draws what it is
given. It is a picture for the eye: the words next to it (names, hotkeys, size) say everything for a screen reader."""
from PySide6.QtCore import QEasingCurve, QRectF, Qt, QVariantAnimation, Signal
from PySide6.QtGui import QColor, QFontMetrics, QPainter, QPen
from PySide6.QtWidgets import QHBoxLayout, QLabel, QSizePolicy, QVBoxLayout, QWidget

from services.layouts.layout_service import monitor_rects

SCREEN_FILL = QColor("#d6dde6")
SCREEN_LINE = QColor("#7d8793")
BOX_COLORS = [QColor(c) for c in ("#d6336c", "#1a5fb4", "#2e7d32", "#e08a00", "#7b3fb5", "#008b8b", "#8a4b00", "#555555")]
DEFAULT_SCREEN = (1920, 1080)


class LayoutSketch(QWidget):
    clicked = Signal()
    ZOOM = 1.06  # How much larger the picture is drawn while it is pointed at.

    def __init__(self, height: int = 110, parent: QWidget | None = None, clickable: bool = False, hint: str = "") -> None:
        """clickable: pressing it says so with `clicked` (it is for opening it larger). Otherwise it lets the press through. hint: what pressing
        it does, in a few words: it shows in a dark bar across the bottom of the picture, and the picture dims when the pointer is over it or
        it has the focus. A clickable picture can be reached with Tab and pressed with Enter or Space."""
        super().__init__(parent)
        self._hint = hint
        self._lit = False  # The pointer is over it, or it has the focus.
        self._zoom = 1.0
        self._zoom_animation = QVariantAnimation(self)
        self._zoom_animation.setDuration(150)
        self._zoom_animation.valueChanged.connect(self._on_zoom)
        self._glide = QVariantAnimation(self)  # Boxes moving to new places (see glide_to).
        self._glide.setDuration(550)
        self._glide.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._glide.setStartValue(0.0)
        self._glide.setEndValue(1.0)
        self._glide.valueChanged.connect(self._on_glide)
        self._glide_from: tuple[list, list] = ([], [])
        self._glide_target: tuple[list, list] = ([], [])
        self.setFixedHeight(height)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self._screen = DEFAULT_SCREEN
        self._monitors = 1  # How many screens the picture is of.
        self._monitor_rects = [(0, 0, *DEFAULT_SCREEN)]  # Where each of them is, on the desktop the boxes are placed on.
        self._origin = (0, 0)  # Where the top left corner of the screens is on the desktop the boxes are placed on.
        self._boxes: list[tuple[int, int, int, int]] = []
        self._detections: list[tuple[int, int, int, int]] = []
        self._reference: list[tuple[int, int, int, int]] = []
        self._reference_labels: list[str] = []
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, not clickable)
        if clickable:
            self.setCursor(Qt.CursorShape.PointingHandCursor)
            if not hint:
                self.setToolTip("Click to see it larger")  # With a hint, the label over the picture says it, so no mouse hint.
            self.setFocusPolicy(Qt.FocusPolicy.TabFocus)  # Reached with Tab (and then framed); a click does not leave a frame on it.
            self.setAccessibleName(hint or "See it larger")
            self.setAccessibleDescription("A picture of the layout. Press Enter to see it larger")

    def enterEvent(self, event) -> None:
        # The zoom and the label are for the mouse: they come when it is over the picture and go when it leaves (the keyboard has its own
        # blue frame while the picture has the focus).
        self._lit = True
        self._zoom_to(self.ZOOM if self._hint else 1.0)
        super().enterEvent(event)

    def leaveEvent(self, event) -> None:
        self._lit = False
        self._zoom_to(1.0)
        super().leaveEvent(event)

    def focusInEvent(self, event) -> None:
        self.update()
        super().focusInEvent(event)

    def focusOutEvent(self, event) -> None:
        self.update()
        super().focusOutEvent(event)

    def keyPressEvent(self, event) -> None:
        if self.testAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents) is False and event.key() in (
            Qt.Key.Key_Return, Qt.Key.Key_Enter, Qt.Key.Key_Space,
        ):
            self.clicked.emit()
            return
        super().keyPressEvent(event)

    def _paint_hint(self, painter: QPainter) -> None:
        """While it is pointed at (or has the focus): a black pill (a rectangle with rounded ends) with white words in the middle says what
        pressing it does. It fades in as the picture zooms, in 0.15 seconds, and fades out the same way."""
        if self.testAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents) or not self._hint:
            return
        progress = max(0.0, min(1.0, (self._zoom - 1.0) / (self.ZOOM - 1.0)))
        if progress > 0:
            painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
            font = painter.font()
            font.setPixelSize(12)
            font.setBold(True)
            painter.setFont(font)
            width = QFontMetrics(font).horizontalAdvance(self._hint) + 28
            pill = QRectF((self.width() - width) / 2, (self.height() - 28) / 2, width, 28)
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(0, 0, 0, int(205 * progress)))
            painter.drawRoundedRect(pill, 9, 9)
            painter.setPen(QColor(255, 255, 255, int(255 * progress)))
            painter.drawText(pill, Qt.AlignmentFlag.AlignCenter, self._hint)
        if self.hasFocus():
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.setPen(QPen(QColor("#1a5fb4"), 2))
            painter.drawRect(self.rect().adjusted(1, 1, -1, -1))

    def _zoom_to(self, target: float) -> None:
        """The picture grows a little while it is pointed at (and goes back when it is not): a short, smooth change."""
        if self._zoom_animation.state() == QVariantAnimation.State.Running:
            self._zoom_animation.stop()
        self._zoom_animation.setStartValue(self._zoom)
        self._zoom_animation.setEndValue(target)
        self._zoom_animation.start()

    def _on_zoom(self, value) -> None:
        self._zoom = float(value)
        self.update()

    def mouseReleaseEvent(self, event) -> None:
        if self.testAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents) or event.button() != Qt.MouseButton.LeftButton:
            return super().mouseReleaseEvent(event)
        if self.rect().contains(event.position().toPoint()):
            self.clicked.emit()

    def set_layout(
        self,
        screen: dict | None,
        boxes: list[tuple[int, int, int, int] | None],
        detections: list[tuple[int, int, int, int]] = (),
    ) -> None:
        """screen: {"width", "height"} or None (a 16:9 screen is drawn). With "screens" (how many) it is that many screens side by
        side, each drawn on its own (each as "monitors" says it is, when it does), and "x", "y" say where the first one is on the desktop. boxes: (x, y, width, height) each, drawn as
        solid boxes. detections: the spots of the Detection Areas, drawn as dotted boxes."""
        self._glide.stop()
        self._screen = (int(screen["width"]), int(screen["height"])) if screen else DEFAULT_SCREEN
        self._monitor_rects = monitor_rects(screen) if screen else [(0, 0, *DEFAULT_SCREEN)]
        self._monitors = len(self._monitor_rects)
        self._origin = (int((screen or {}).get("x") or 0), int((screen or {}).get("y") or 0))
        self._boxes = [box for box in boxes if box]
        self._detections = list(detections)
        self.update()

    def glide_to(
        self, screen: dict | None, boxes: list, detections: list, start_boxes: list | None = None, start_detections: list | None = None,
    ) -> None:
        """Like set_layout, but the boxes move smoothly from where they are drawn now (or from `start_boxes`) to their new places.
        A kind of box whose number changes is just shown."""
        before = (list(self._boxes if start_boxes is None else start_boxes), list(self._detections if start_detections is None else start_detections))
        self.set_layout(screen, boxes, detections)
        target = (self._boxes, self._detections)
        self._glide_from = tuple(old if len(old) == len(new) else new for old, new in zip(before, target))
        self._glide_target = target
        self._on_glide(0.0)
        self._glide.start()

    def _on_glide(self, value) -> None:
        share = float(value)
        self._boxes, self._detections = (
            [tuple(a + (b - a) * share for a, b in zip(old, new)) for old, new in zip(olds, news)]
            for olds, news in zip(self._glide_from, self._glide_target)
        )
        self.update()

    def set_reference(self, rects: list[tuple[int, int, int, int]], labels: list[str] | None = None) -> None:
        """Screens to draw over the picture in a hard red line, as (x, y, width, height) where the top left corner of the screen the layout was
        made for is (0, 0): the viewer's own screens, with the main one at (0, 0) and the others where they are around it (a screen to the left
        has a negative x). `labels` are written inside each, at the bottom left (the screens' numbers). The picture grows to show them whole."""
        self._reference = list(rects)
        self._reference_labels = list(labels or [])
        self.update()

    def paintEvent(self, _event) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setClipRect(self.rect().adjusted(1, 1, -1, -1))  # The picture grows inside its frame, never past it.
        if self._zoom != 1.0:
            # Pointed at: the picture grows a little.
            painter.translate(self.width() / 2, self.height() / 2)
            painter.scale(self._zoom, self._zoom)
            painter.translate(-self.width() / 2, -self.height() / 2)
        margin_x = margin_y = 4
        if self._hint and not self.testAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents):
            # Room around the picture for it to grow into, so it never touches the sides or the top when it is pointed at.
            margin_x = max(4.0, (self.width() - (self.width() - 6) / self.ZOOM) / 2)
            margin_y = max(4.0, (self.height() - (self.height() - 6) / self.ZOOM) / 2)
        width, height = self._screen
        # The picture is as large as the screen and the red lines together, so both are seen whole.
        first_x = min([0] + [x for x, _y, _w, _h in self._reference])
        first_y = min([0] + [y for _x, y, _w, _h in self._reference])
        extent_w = max([width] + [x + w for x, _y, w, _h in self._reference]) - first_x
        extent_h = max([height] + [y + h for _x, y, _w, h in self._reference]) - first_y
        scale = min((self.width() - 2 * margin_x) / extent_w, (self.height() - 2 * margin_y) / extent_h)
        shown_w, shown_h = width * scale, height * scale
        # Where the corner of the layout's own screen is: a screen of the viewer's that lies to the left or above it goes before it.
        left = (self.width() - extent_w * scale) / 2 - first_x * scale
        top = (self.height() - extent_h * scale) / 2 - first_y * scale
        # Each screen on its own, with square corners, and its number in a corner when there are several.
        painter.setPen(QPen(SCREEN_LINE, 1))
        painter.setBrush(SCREEN_FILL)
        shown_monitors = [
            QRectF(left + (x - self._origin[0]) * scale, top + (y - self._origin[1]) * scale, w * scale, h * scale)
            for x, y, w, h in self._monitor_rects
        ]
        number_font = painter.font()
        number_font.setPixelSize(max(9, min(13, int(shown_h / 6))))
        for monitor in shown_monitors:
            painter.drawRect(monitor.adjusted(0.5, 0.5, -0.5, -0.5))
        for index, (x, y, box_w, box_h) in enumerate(self._boxes):
            x, y = x - self._origin[0], y - self._origin[1]
            color = BOX_COLORS[index % len(BOX_COLORS)]
            fill = QColor(color)
            fill.setAlpha(60)
            painter.setPen(QPen(color, 1.6))
            painter.setBrush(fill)
            rect = QRectF(left + x * scale, top + y * scale, max(box_w * scale, 2), max(box_h * scale, 2))
            painter.drawRect(rect.intersected(QRectF(left, top, shown_w, shown_h)))
        # A Detection Area is a dotted square with no fill: it is a spot that is watched, not text that is read.
        painter.setBrush(Qt.BrushStyle.NoBrush)
        for index, (x, y, box_w, box_h) in enumerate(self._detections):
            x, y = x - self._origin[0], y - self._origin[1]
            # Each one has its own color, carrying on after the colors of the boxes.
            painter.setPen(QPen(BOX_COLORS[(len(self._boxes) + index) % len(BOX_COLORS)], 1.8, Qt.PenStyle.DotLine))
            rect = QRectF(left + x * scale, top + y * scale, max(box_w * scale, 7), max(box_h * scale, 7))
            painter.drawRect(rect.intersected(QRectF(left, top, shown_w, shown_h)))
        # The numbers of the screens, over the boxes so they can be read.
        if self._monitors > 1:
            painter.setFont(number_font)
            painter.setPen(QPen(QColor("#4a525c")))
            for number, monitor in enumerate(shown_monitors):
                painter.drawText(monitor.adjusted(4, 2, -4, -2), Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft, str(number + 1))
        # The viewer's own screen(s): a hard red line.
        painter.setPen(QPen(QColor("#e30000"), 2.2))
        for index, (x, y, ref_w, ref_h) in enumerate(self._reference):
            box = QRectF(left + x * scale, top + y * scale, ref_w * scale, ref_h * scale)
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.drawRect(box)
            if index < len(self._reference_labels) and self._reference_labels[index]:
                font = painter.font()
                font.setBold(True)
                font.setPixelSize(max(11, min(18, int(box.height() / 4))))
                painter.setFont(font)
                painter.drawText(box.adjusted(5, 2, -5, -3), Qt.AlignmentFlag.AlignBottom | Qt.AlignmentFlag.AlignLeft, self._reference_labels[index])
        painter.resetTransform()
        painter.setClipping(False)
        self._paint_hint(painter)


class _Swatch(QWidget):
    """A tiny box drawn the way the sketch draws a kind of box: solid for a Read Area, dotted for a Detection Area."""

    def __init__(self, dotted: bool, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._dotted = dotted
        self.setFixedSize(26, 16)
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)

    def paintEvent(self, _event) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        color = BOX_COLORS[1]
        rect = QRectF(2, 2, self.width() - 4, self.height() - 4)
        if self._dotted:
            painter.setPen(QPen(color, 1.8, Qt.PenStyle.DotLine))
            painter.setBrush(Qt.BrushStyle.NoBrush)
        else:
            fill = QColor(color)
            fill.setAlpha(60)
            painter.setPen(QPen(color, 1.6))
            painter.setBrush(fill)
        painter.drawRect(rect)


def legend_row(parent: QWidget, has_boxes: bool, has_detections: bool, size: int = 11, centered: bool = False, vertical: bool = False) -> QWidget:
    """What the lines of a sketch are, with a small picture of each: a solid box is a Read Area, a dotted box is a Detection
    Area (an automation that watches a spot). Only what the sketch has is named. vertical: one under the other (a narrow place)."""
    row = QWidget(parent)
    entries = []
    if has_boxes:
        entries.append((False, "Solid box: a Read Area"))
    if has_detections:
        entries.append((True, "Dotted box: a Detection Area (an automation)"))

    def entry_row(dotted: bool, words: str) -> QHBoxLayout:
        line = QHBoxLayout()
        line.setContentsMargins(0, 0, 0, 0)
        line.setSpacing(6)
        line.addWidget(_Swatch(dotted, row))
        label = QLabel(words, row)
        label.setStyleSheet(f"color: #444444; font-size: {size}px; background: transparent;")
        line.addWidget(label)
        return line

    if vertical:
        column = QVBoxLayout(row)
        column.setContentsMargins(0, 0, 0, 0)
        column.setSpacing(2)
        for dotted, words in entries:
            column.addLayout(entry_row(dotted, words))
        row.setVisible(bool(entries))
        return row
    layout = QHBoxLayout(row)
    layout.setContentsMargins(0, 0, 0, 0)
    layout.setSpacing(6)
    if centered:
        layout.addStretch()
    for position, (dotted, words) in enumerate(entries):
        if position:
            layout.addSpacing(12)
        layout.addLayout(entry_row(dotted, words))
    layout.addStretch()
    row.setVisible(bool(entries))
    return row

"""A layout's preview, large: the screen it was made for with its boxes on it, each with its name and hotkey (drawn as key caps).
Zooming and moving work like the picture in the Image Processing window and the Debug Console: the mouse wheel zooms around
the pointer, dragging moves, and a slider and a box set the zoom in percent. A layout with several tabs of Read Areas shows
them as tabs along the top left, like the page tabs in the Area Editor. This window only draws what the layout's entry says."""
from PySide6.QtCore import QPoint, QRectF, QSize, Qt, QTimer
from PySide6.QtGui import QColor, QFont, QFontMetrics, QPainter, QPen
from PySide6.QtWidgets import (
    QCheckBox,
    QDialog,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QTabBar,
    QVBoxLayout,
    QWidget,
)

from services.layouts.layout_catalog_service import CatalogEntry
from services.layouts.layout_service import monitor_rects
from ui.hotkeys.hotkey_button import HotkeyCaps, cap_height, caps_of, caps_width, paint_caps
from ui.widgets.step_slider import StepSlider
from ui.layouts.layout_sketch import BOX_COLORS, DEFAULT_SCREEN, SCREEN_FILL, SCREEN_LINE, legend_row
from ui.widgets.zoom_image_view import WHEEL_STEP, ZOOM_DEFAULT, ZOOM_MAX, ZOOM_MIN, PanZoomLabel

MARGIN = 12
# The names and hotkeys are drawn this big at 100% zoom; they follow the zoom (never smaller or larger than these limits),
# so zoomed out they are small and out of the way, and zooming in is how they are read.
TEXT_POINTS = 10
TEXT_SCALE_MIN, TEXT_SCALE_MAX = 0.75, 1.6
CHIP_BACKGROUND = QColor(0, 0, 0, 185)
GAP = 4
# The tabs look like the page tabs in the Area Editor, along the top left of the preview.
TAB_STYLE = (
    "QTabBar { border: none; background: transparent; }"
    "QTabBar::tab { font-size: 13px; font-weight: bold; padding: 6px 18px; color: #555555;"
    " background-color: #e0e0e0; border: 1px solid #adadad; border-bottom: none; border-radius: 0; margin: 0; }"
    "QTabBar::tab:first, QTabBar::tab:only-one { border-top-left-radius: 6px; }"
    "QTabBar::tab:last { border-top-right-radius: 6px; }"
    "QTabBar::tab:selected { color: #000000; background-color: #ffffff; border-color: #5b9bd5; }"
    "QTabBar::tab:hover:!selected { background-color: #cfcfcf; }"
)


class _Canvas(PanZoomLabel):
    """The screen, drawn at `percent` of its real size."""

    def __init__(self, entry: CatalogEntry, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._entry = entry
        self._screen = (int(entry.screen["width"]), int(entry.screen["height"])) if entry.screen else DEFAULT_SCREEN
        # A layout made for several screens: each drawn on its own where it is (as in the small picture). "x" and "y" say
        # where the first one is on the desktop, which is where the boxes are placed from.
        self._monitor_rects = monitor_rects(entry.screen)
        self._monitors = max(1, len(self._monitor_rects))
        self._origin = (int((entry.screen or {}).get("x") or 0), int((entry.screen or {}).get("y") or 0))
        self._page: int | None = None  # The tab shown; None: all the boxes (a layout with one tab).
        self.percent = ZOOM_DEFAULT
        self._factor = 1.0
        self._show_detections = True
        self._label_font = QFont("Segoe UI", TEXT_POINTS, QFont.Weight.Bold)
        self._caps_font = QFont("Segoe UI", TEXT_POINTS)
        self._resize()

    def screen_size(self) -> tuple[int, int]:
        return self._screen

    def set_percent(self, percent: int) -> None:
        self.percent = percent
        self._resize()
        self.update()

    def set_page(self, page: int | None) -> None:
        self._page = page
        self.update()

    def set_show_detections(self, shown: bool) -> None:
        """Whether the Detection Areas (the automations) are drawn, with their names."""
        self._show_detections = shown
        self.update()

    @property
    def scale(self) -> float:
        return self.percent / 100

    def _resize(self) -> None:
        self.setFixedSize(QSize(round(self._screen[0] * self.scale) + 2 * MARGIN, round(self._screen[1] * self.scale) + 2 * MARGIN))

    def _rect(self, region) -> QRectF:
        x, y, width, height = region
        x, y = x - self._origin[0], y - self._origin[1]
        return QRectF(MARGIN + x * self.scale, MARGIN + y * self.scale, max(width * self.scale, 3), max(height * self.scale, 3))

    def paintEvent(self, _event) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        self._factor = max(TEXT_SCALE_MIN, min(TEXT_SCALE_MAX, self.percent / 50))
        self._label_font = QFont("Segoe UI", TEXT_POINTS * self._factor, QFont.Weight.Bold)
        self._caps_font = QFont("Segoe UI", TEXT_POINTS * self._factor)
        screen = QRectF(MARGIN, MARGIN, self._screen[0] * self.scale, self._screen[1] * self.scale)
        # Each screen on its own with square corners, and its number in a corner when there are several.
        painter.setPen(QPen(SCREEN_LINE, 1.5))
        painter.setBrush(SCREEN_FILL)
        monitors = [self._rect(region).adjusted(1, 1, -1, -1) for region in self._monitor_rects] or [screen.adjusted(1, 1, -1, -1)]
        for monitor in monitors:
            painter.drawRect(monitor)
        # A box keeps its own color on every tab: the color comes from its place among all of the layout's boxes, and the
        # Detection Areas carry on after them, so changing tab changes no color.
        with_spot = [area for area in self._entry.areas if area.region]
        colors = {id(area): BOX_COLORS[number % len(BOX_COLORS)] for number, area in enumerate(with_spot)}
        shown = [area for area in with_spot if self._page is None or area.page == self._page]
        rects = [self._rect(area.region).intersected(screen) for area in shown]
        for area, rect in zip(shown, rects):
            color = colors[id(area)]
            fill = QColor(color)
            fill.setAlpha(70)
            painter.setPen(QPen(color, 2))
            painter.setBrush(fill)
            painter.drawRect(rect)
        painter.setBrush(Qt.BrushStyle.NoBrush)
        for index, region in enumerate(self._entry.detections if self._show_detections else []):
            color = BOX_COLORS[(len(with_spot) + index) % len(BOX_COLORS)]
            painter.setPen(QPen(color, 2, Qt.PenStyle.DotLine))
            painter.drawRect(self._rect(region).intersected(screen))
        spots = [self._rect(region).intersected(screen) for region in (self._entry.detections if self._show_detections else [])]
        taken = list(rects) + spots
        for index, spot in enumerate(spots):
            # A Detection Area has a name, and no hotkey: it is written beside its dotted box in the box's color.
            name = self._entry.detection_names[index] if index < len(self._entry.detection_names) else ""
            if name:
                self._draw_texts(painter, spot, name, None, taken, BOX_COLORS[(len(with_spot) + index) % len(BOX_COLORS)])
        for area, rect in zip(shown, rects):
            self._draw_texts(painter, rect, area.name, area.hotkey, taken, colors[id(area)])
        if self._monitors > 1:
            painter.setPen(QPen(QColor("#4a525c")))
            painter.setFont(QFont("Segoe UI", TEXT_POINTS * self._factor, QFont.Weight.Bold))
            for number, monitor in enumerate(monitors, start=1):
                painter.drawText(monitor.adjusted(8, 4, -8, -4), Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft, f"Screen {number}")

    def _name_chip(self, painter: QPainter, rect: QRectF, text: str, color: QColor) -> None:
        painter.setPen(QPen(color, max(1.0, 1.6 * self._factor)))
        painter.setBrush(CHIP_BACKGROUND)
        painter.drawRoundedRect(rect, 5 * self._factor, 5 * self._factor)
        painter.setPen(QColor(255, 255, 255))
        painter.setFont(self._label_font)
        painter.drawText(rect, Qt.AlignmentFlag.AlignCenter, text)

    def _key_chip(self, painter: QPainter, rect: QRectF, hotkey: str, color: QColor) -> None:
        """The hotkey as key caps on a dark chip."""
        painter.setPen(QPen(color, max(1.0, 1.6 * self._factor)))
        painter.setBrush(CHIP_BACKGROUND)
        painter.drawRoundedRect(rect, 5 * self._factor, 5 * self._factor)
        paint_caps(painter, rect, caps_of(hotkey) or [], self._caps_font, QColor("#000000"))

    def _draw_texts(
        self, painter: QPainter, box: QRectF, name: str, hotkey: str | None, taken: list[QRectF], color: QColor
    ) -> None:
        """A box's name with its hotkey (as key caps) under it. In the box when it fits there, else beside it: under it,
        over it or at its side, wherever there is room. Beside it, they have the box's color on their edge, and they are as
        small as the zoom makes them, so they stay out of the way until the picture is zoomed in."""
        metrics = QFontMetrics(self._label_font)
        pad = max(3, round(6 * self._factor))
        gap = max(1, round(GAP * self._factor))
        line = metrics.height() + pad
        name_w = metrics.horizontalAdvance(name) + 2 * pad
        caps = caps_of(hotkey) if hotkey else None
        key_w = caps_width(caps, self._caps_font) + 2 * pad if caps else 0
        key_h = cap_height(self._caps_font) + pad + 2
        width = max(name_w, key_w)
        height = line + (gap + key_h if caps else 0)

        def draw(spot: QRectF) -> None:
            centre_x = spot.center().x()
            self._name_chip(painter, QRectF(centre_x - name_w / 2, spot.y(), name_w, line), name, color)
            if caps:
                self._key_chip(painter, QRectF(centre_x - key_w / 2, spot.y() + line + gap, key_w, key_h), hotkey, color)

        centre = box.center()
        if box.width() >= width + 6 and box.height() >= height + 6:
            draw(QRectF(centre.x() - width / 2, centre.y() - height / 2, width, height))
            return
        # Close first, then a little further out; under, over, at the sides, and lined up with a corner of the box.
        spots = []
        for distance in (gap, gap * 3, gap * 6, gap * 10):
            spots += [
                QRectF(centre.x() - width / 2, box.bottom() + distance, width, height),
                QRectF(centre.x() - width / 2, box.top() - height - distance, width, height),
                QRectF(box.right() + distance, centre.y() - height / 2, width, height),
                QRectF(box.left() - width - distance, centre.y() - height / 2, width, height),
                QRectF(box.left(), box.bottom() + distance, width, height),
                QRectF(box.right() - width, box.bottom() + distance, width, height),
                QRectF(box.left(), box.top() - height - distance, width, height),
                QRectF(box.right() - width, box.top() - height - distance, width, height),
            ]
        room = QRectF(self.rect()).adjusted(2, 2, -2, -2)
        spot = next((s for s in spots if room.contains(s) and not any(s.intersects(other) for other in taken if other is not box)), spots[0])
        draw(spot)
        taken.append(spot)


class LayoutPreviewDialog(QDialog):
    def __init__(self, entry: CatalogEntry, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(f"Preview: {entry.name}")
        # 780 by 540, but never more than nine tenths of the screen it opens on (a small screen, or a high display scaling).
        room = self.screen().availableGeometry() if self.screen() is not None else None
        self.resize(min(780, int(room.width() * 0.9)) if room else 780, min(540, int(room.height() * 0.9)) if room else 540)
        layout = QVBoxLayout(self)

        pages = entry.pages if len(entry.pages) > 1 else []
        self._tabs: QTabBar | None = None
        if pages:
            note = QLabel(f"This layout has {len(pages)} tabs of Read Areas. Pick a tab to see its boxes.", self)
            note.setStyleSheet("font-weight: bold;")
            layout.addWidget(note)

        # The top row: the tabs at the left and the zoom at the right.
        top = QHBoxLayout()
        top.setSpacing(0)
        if pages:
            self._tabs = QTabBar(self)
            self._tabs.setShape(QTabBar.Shape.RoundedNorth)
            self._tabs.setDrawBase(False)
            self._tabs.setExpanding(False)
            self._tabs.setAccessibleName("Tabs of Read Areas")
            self._tabs.setStyleSheet(TAB_STYLE)
            for number, name in enumerate(pages):
                # The name and how many boxes are on the tab, like the tabs in the Area Editor.
                self._tabs.addTab(f"{name} ({sum(1 for area in entry.areas if area.region and area.page == number)})")
            top.addWidget(self._tabs)
        top.addStretch()
        zoom_label = QLabel("Zoom:", self)
        top.addWidget(zoom_label)
        top.addSpacing(6)
        self._zoom = StepSlider(ZOOM_MIN, ZOOM_MAX, 10, 100, self, "%", "Preview zoom")
        self._zoom.setFixedWidth(210)
        self._zoom.slider().setAccessibleDescription("How big the preview is shown, in percent. The mouse wheel zooms too, and dragging moves it")
        top.addWidget(self._zoom)
        top.addSpacing(6)
        self._reset = QPushButton("Reset", self)
        self._reset.setAccessibleDescription("Show all of the screen again, as large as fits")
        self._reset.clicked.connect(self._fit)
        top.addWidget(self._reset)
        layout.addLayout(top)

        self._canvas = _Canvas(entry)
        self._canvas.setAccessibleName("Layout preview")
        self._scroll = QScrollArea(self)
        self._scroll.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._canvas.set_scroll_area(self._scroll)
        self._canvas.zoom_requested.connect(self._on_wheel)
        self._scroll.setWidget(self._canvas)
        self._scroll.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        layout.addWidget(self._scroll, 1)

        # In the middle under the picture: what the solid and the dotted boxes are.
        layout.addWidget(legend_row(self, any(area.region for area in entry.areas), bool(entry.detections), 12, centered=True))

        # Then, when the layout has automations: a box to show or hide them (their dotted boxes and names).
        if entry.detections:
            self._show_automations = QCheckBox("Show Automations", self)
            self._show_automations.setChecked(True)
            self._show_automations.setAccessibleDescription("Show or hide the dotted boxes of the Detection Areas and their names")
            self._show_automations.toggled.connect(self._canvas.set_show_detections)
            layout.addWidget(self._show_automations)

        # The bottom row: the areas that have no box of their own, one over the other at the left, and Close at the right.
        bottom = QHBoxLayout()
        no_spot = [area for area in entry.areas if not area.region]
        stack = QVBoxLayout()
        stack.setSpacing(2)
        for area in no_spot:
            # What kind it is, then its name: "Quick Read Area: Quick Read Area 1", "Clipboard / Selected Text: Clipboard".
            kind = "Clipboard / Selected Text" if area.kind == "Clipboard" else "Quick Read Area"
            line = QHBoxLayout()
            line.setSpacing(8)
            line.addWidget(QLabel(f"{kind}: {area.name}", self))
            line.addWidget(HotkeyCaps(area.hotkey, self))
            line.addStretch()
            stack.addLayout(line)
        bottom.addLayout(stack)
        bottom.addStretch()
        close = QPushButton("Close", self)
        close.setDefault(True)
        close.clicked.connect(self.accept)
        bottom.addWidget(close, 0, Qt.AlignmentFlag.AlignBottom)
        layout.addLayout(bottom)

        self._zoom.value_changed.connect(self._canvas.set_percent)
        self._fitted = False
        if self._tabs is not None:
            self._tabs.currentChanged.connect(lambda index: self._canvas.set_page(index))
        self._canvas.set_page(0 if self._tabs is not None else None)

    # -- zoom, like the Image Processing window's picture --------------------------------------------------

    def showEvent(self, event) -> None:
        super().showEvent(event)
        if not self._fitted:
            QTimer.singleShot(0, self._fit)  # Once the window has its real size.

    def _fit(self) -> None:
        """As large as all of the screen fits (up to 100%)."""
        self._fitted = True
        room = self._scroll.viewport().size()
        width, height = self._canvas.screen_size()
        percent = int(min((room.width() - 2 * MARGIN) / width, (room.height() - 2 * MARGIN) / height) * 100)
        self._zoom.set_value(max(ZOOM_MIN, min(ZOOM_DEFAULT, percent)))
        self._canvas.set_percent(self._zoom.value())

    def _on_wheel(self, angle_delta: int, local_pos: QPoint) -> None:
        """Zooms around the pointer: the spot under it stays where it is on the screen."""
        old_w, old_h = self._canvas.width(), self._canvas.height()
        h_bar, v_bar = self._scroll.horizontalScrollBar(), self._scroll.verticalScrollBar()
        fraction_x, fraction_y = local_pos.x() / max(old_w, 1), local_pos.y() / max(old_h, 1)
        viewport_x, viewport_y = local_pos.x() - h_bar.value(), local_pos.y() - v_bar.value()
        step = WHEEL_STEP if angle_delta > 0 else -WHEEL_STEP
        self._zoom.set_value(max(ZOOM_MIN, min(ZOOM_MAX, self._zoom.value() + step)))
        h_bar.setValue(round(fraction_x * self._canvas.width() - viewport_x))
        v_bar.setValue(round(fraction_y * self._canvas.height() - viewport_y))

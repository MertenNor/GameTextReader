"""A picture viewer with the navigation of the Image Processing window: the mouse wheel
zooms around the pointer, dragging pans, and a slider and box set the zoom in percent.
Used by the Image Processing window and the Debug Console. No settings logic in here:
callers hand it a picture and read nothing back.
"""
from PIL import Image
from PySide6.QtCore import QEvent, QPoint, Qt, Signal
from PySide6.QtGui import QPixmap
from PySide6.QtWidgets import QHBoxLayout, QLabel, QScrollArea, QSizePolicy, QSlider, QSpinBox, QVBoxLayout, QWidget

from ui.read_areas.screen_snapshot import pil_to_qpixmap

ZOOM_MIN = 10
ZOOM_MAX = 400
ZOOM_DEFAULT = 100
WHEEL_STEP = 10
DRAG_THRESHOLD = 4


class PanZoomLabel(QLabel):
    """A QLabel that reports where it was clicked (for the color mask's
    "Pick From Preview" mode) and, when zoomed in past its scroll area's
    viewport, can be click-dragged to pan around - same left mouse button,
    told apart by whether the mouse actually moved past a small threshold
    before release. Also reports plain hover position/exit (no button held),
    which the dialog uses to drive the pick-mode magnifier."""

    clicked_at = Signal(QPoint)
    hovered_at = Signal(QPoint)
    hover_left = Signal()
    zoom_requested = Signal(int, QPoint)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._scroll_area: QScrollArea | None = None
        self._press_pos: QPoint | None = None
        self._press_global: QPoint | None = None
        self._press_scroll: tuple[int, int] | None = None
        self._dragging = False
        self._idle_cursor = Qt.CursorShape.OpenHandCursor
        self.setCursor(self._idle_cursor)
        self.setMouseTracking(True)

    def set_scroll_area(self, scroll_area: QScrollArea) -> None:
        self._scroll_area = scroll_area
        # The wheel zooms anywhere in the frame, not only over the picture itself.
        scroll_area.viewport().installEventFilter(self)

    def eventFilter(self, watched, event) -> bool:
        if event.type() == QEvent.Type.Wheel and watched is self._scroll_area.viewport():
            inside = event.position().toPoint() - self.pos()
            self.zoom_requested.emit(
                event.angleDelta().y(), QPoint(max(0, min(self.width() - 1, inside.x())), max(0, min(self.height() - 1, inside.y())))
            )
            return True
        return super().eventFilter(watched, event)

    def set_idle_cursor(self, cursor: Qt.CursorShape) -> None:
        self._idle_cursor = cursor
        if not self._dragging:
            self.setCursor(cursor)

    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self._press_pos = event.position().toPoint()
            self._press_global = event.globalPosition().toPoint()
            if self._scroll_area is not None:
                self._press_scroll = (
                    self._scroll_area.horizontalScrollBar().value(),
                    self._scroll_area.verticalScrollBar().value(),
                )
            self._dragging = False
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event) -> None:
        if self._press_global is not None and event.buttons() & Qt.MouseButton.LeftButton:
            delta = event.globalPosition().toPoint() - self._press_global
            if not self._dragging and (abs(delta.x()) > DRAG_THRESHOLD or abs(delta.y()) > DRAG_THRESHOLD):
                self._dragging = True
                self.setCursor(Qt.CursorShape.ClosedHandCursor)
            if self._dragging and self._scroll_area is not None and self._press_scroll is not None:
                start_x, start_y = self._press_scroll
                self._scroll_area.horizontalScrollBar().setValue(start_x - delta.x())
                self._scroll_area.verticalScrollBar().setValue(start_y - delta.y())

        self.hovered_at.emit(event.position().toPoint())
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton and self._press_pos is not None:
            if not self._dragging:
                self.clicked_at.emit(self._press_pos)
            self.setCursor(self._idle_cursor)
        self._press_pos = None
        self._press_global = None
        self._press_scroll = None
        self._dragging = False
        super().mouseReleaseEvent(event)

    def leaveEvent(self, event) -> None:
        self.hover_left.emit()
        super().leaveEvent(event)

    def wheelEvent(self, event) -> None:
        # Accepted (not passed to super()) so the scroll area doesn't also
        # try to scroll - plain scrolling zooms instead of panning here.
        self.zoom_requested.emit(event.angleDelta().y(), event.position().toPoint())
        event.accept()


class ZoomImageView(QWidget):
    """The picture, its scroll area and the zoom controls."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._image: Image.Image | None = None
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)

        self._scroll = QScrollArea(self)
        self._scroll.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.label = PanZoomLabel()
        self.label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.label.set_scroll_area(self._scroll)
        self.label.zoom_requested.connect(self._on_wheel)
        self._scroll.setWidget(self.label)
        self._scroll.setMinimumHeight(60)
        self._scroll.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        layout.addWidget(self._scroll, 1)

        controls = QHBoxLayout()
        controls.addWidget(QLabel("Zoom:", self))
        self._slider = QSlider(Qt.Orientation.Horizontal, self)
        self._slider.setRange(ZOOM_MIN, ZOOM_MAX)
        self._slider.setValue(ZOOM_DEFAULT)
        self._slider.setAccessibleName("Image Zoom")
        self._slider.setAccessibleDescription("How big the image is shown, in percent. The mouse wheel zooms too")
        controls.addWidget(self._slider, 1)
        self._spinbox = QSpinBox(self)
        self._spinbox.setRange(ZOOM_MIN, ZOOM_MAX)
        self._spinbox.setValue(ZOOM_DEFAULT)
        self._spinbox.setSuffix("%")
        self._spinbox.setAccessibleName("Image Zoom Percent")
        controls.addWidget(self._spinbox)
        layout.addLayout(controls)
        self._slider.valueChanged.connect(self._spinbox.setValue)
        self._spinbox.valueChanged.connect(self._on_zoom_changed)

    def zoom(self) -> int:
        return self._spinbox.value()

    def set_message(self, text: str) -> None:
        """No picture: shows the text instead."""
        self._image = None
        self.label.setPixmap(QPixmap())
        self.label.setText(text)
        self.label.setMinimumSize(0, 0)
        self.label.setMaximumSize(16777215, 16777215)
        self.label.adjustSize()

    def set_image(self, image: Image.Image, fit: bool = False) -> None:
        """Shows the picture at the current zoom, or at the largest zoom (up to 100%) where all of it fits."""
        self._image = image
        if fit:
            room = self._scroll.viewport().size()
            if image.width and image.height and room.width() > 0 and room.height() > 0:
                percent = int(min(room.width() / image.width, room.height() / image.height) * 100)
                self._set_zoom(max(ZOOM_MIN, min(ZOOM_DEFAULT, percent)))
        self._render()

    def _set_zoom(self, percent: int) -> None:
        for widget in (self._slider, self._spinbox):
            widget.blockSignals(True)
            widget.setValue(percent)
            widget.blockSignals(False)

    def _on_zoom_changed(self, percent: int) -> None:
        self._set_zoom(percent)
        self._render()

    def _render(self) -> None:
        if self._image is None:
            return
        zoom = self._spinbox.value() / 100
        pixmap = pil_to_qpixmap(self._image).scaled(
            max(1, round(self._image.width * zoom)),
            max(1, round(self._image.height * zoom)),
            Qt.AspectRatioMode.KeepAspectRatio,
            Qt.TransformationMode.SmoothTransformation,
        )
        self.label.setText("")
        self.label.setFixedSize(pixmap.size())
        self.label.setPixmap(pixmap)

    def _on_wheel(self, angle_delta: int, local_pos: QPoint) -> None:
        old = self.label.pixmap()
        if self._image is None or old is None or old.isNull() or old.width() == 0 or old.height() == 0:
            return
        h_bar = self._scroll.horizontalScrollBar()
        v_bar = self._scroll.verticalScrollBar()
        # Keeps the pixel under the pointer where it is on screen while zooming.
        fraction_x = local_pos.x() / old.width()
        fraction_y = local_pos.y() / old.height()
        viewport_x = local_pos.x() - h_bar.value()
        viewport_y = local_pos.y() - v_bar.value()
        step = WHEEL_STEP if angle_delta > 0 else -WHEEL_STEP
        self._on_zoom_changed(max(ZOOM_MIN, min(ZOOM_MAX, self._spinbox.value() + step)))
        new = self.label.pixmap()
        if new is None or new.isNull():
            return
        h_bar.setValue(round(fraction_x * new.width() - viewport_x))
        v_bar.setValue(round(fraction_y * new.height() - viewport_y))

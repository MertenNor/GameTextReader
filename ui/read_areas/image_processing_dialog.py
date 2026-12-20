"""Per-area image preprocessing settings window: lets the user tune
brightness/contrast/etc. and a color mask, with a live preview against a
fresh screenshot of the area's own capture region before OCR ever runs.

The actual pixel-crunching lives in services/ocr/image_processing_service.py
(zero Qt) - this dialog only grabs a preview screenshot via
services/automation/screen_capture_service.py, feeds slider/color-mask values into
image_processing_service.process_image(), and displays the result.
"""
import logging
from dataclasses import replace

from PIL import Image
from PySide6.QtCore import QPoint, QRect, Qt, QTimer, Signal
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent, QColor, QCursor, QImage, QPainter, QPen, QPixmap
from PySide6.QtWidgets import (
    QCheckBox,
    QColorDialog,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QGroupBox,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QMessageBox,
    QPushButton,
    QRadioButton,
    QScrollArea,
    QSlider,
    QSpinBox,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from services.ocr import image_presets
from services.ocr.image_processing_service import (
    ImageProcessingSettings,
    fill_color_hex,
    mask_input_image,
    process_image,
)
from services.automation.read_service import ReadOptions, read_image
from services.automation.screen_capture_service import capture_region
from services.speech.tts_service import TtsService
from ui import window_memory
from ui.constants import DANGER_BUTTON_STYLE
from ui.widgets.zoom_image_view import PanZoomLabel

PREVIEW_SIZE = 320
DEBOUNCE_MS = 50
FLOAT_SCALE = 100
ZOOM_MIN = 10
ZOOM_MAX = 400
ZOOM_DEFAULT = 100

MAGNIFIER_ZOOM = 10
MAGNIFIER_SAMPLE = 15  # odd, so there's a true center pixel under the cursor
MAGNIFIER_SIZE = MAGNIFIER_SAMPLE * MAGNIFIER_ZOOM


SWATCH_SIZE = 48


class _MagnifierWindow(QLabel):
    """A small always-on-top loupe that follows the cursor while picking a
    color from the preview, showing the pixels around it at 10x with a
    crosshair over the exact pixel that would be picked - lets the user see
    past anti-aliased text edges to the real color underneath."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent, Qt.WindowType.ToolTip | Qt.WindowType.FramelessWindowHint)
        self.setAttribute(Qt.WidgetAttribute.WA_ShowWithoutActivating)
        self.setFixedSize(MAGNIFIER_SIZE, MAGNIFIER_SIZE)
        self.setStyleSheet("background-color: black; border: 2px solid white;")

    def show_at(self, image: Image.Image, center_x: int, center_y: int, global_pos: QPoint) -> None:
        half = MAGNIFIER_SAMPLE // 2
        left = max(0, min(center_x - half, image.width - 1))
        top = max(0, min(center_y - half, image.height - 1))
        right = min(image.width, center_x + half + 1)
        bottom = min(image.height, center_y + half + 1)

        crop = image.convert("RGB").crop((left, top, right, bottom))
        pixmap = _pil_to_qpixmap(crop).scaled(
            MAGNIFIER_SIZE, MAGNIFIER_SIZE, Qt.AspectRatioMode.IgnoreAspectRatio, Qt.TransformationMode.FastTransformation
        )

        painter = QPainter(pixmap)
        pen = QPen(QColor(255, 0, 0))
        pen.setWidth(1)
        painter.setPen(pen)
        cx, cy = pixmap.width() // 2, pixmap.height() // 2
        painter.drawLine(cx, 0, cx, pixmap.height())
        painter.drawLine(0, cy, pixmap.width(), cy)
        painter.end()

        self.setPixmap(pixmap)
        self.move(global_pos.x() - MAGNIFIER_SIZE - 24, global_pos.y() + 24)
        self.show()


class _FloatSliderRow(QWidget):
    """One labeled slider + spinbox + reset button for a single float field."""

    def __init__(self, label: str, minimum: float, maximum: float, default: float, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._default = default
        self.changed = None  # assigned by the owning dialog after construction

        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)

        name_label = QLabel(label, self)
        name_label.setFixedWidth(80)
        layout.addWidget(name_label)

        self.slider = QSlider(Qt.Orientation.Horizontal, self)
        self.slider.setRange(round(minimum * FLOAT_SCALE), round(maximum * FLOAT_SCALE))
        self.slider.setAccessibleName(label)
        layout.addWidget(self.slider, 1)

        self.spinbox = QDoubleSpinBox(self)
        self.spinbox.setRange(minimum, maximum)
        self.spinbox.setSingleStep(0.01)
        self.spinbox.setDecimals(2)
        self.spinbox.setAccessibleName(f"{label} value")
        layout.addWidget(self.spinbox)

        reset_button = QPushButton("Reset", self)
        reset_button.setAccessibleDescription(f"Reset {label} to default")
        reset_button.clicked.connect(self.reset)
        layout.addWidget(reset_button)

        self.slider.valueChanged.connect(self._on_slider_changed)
        self.spinbox.valueChanged.connect(self._on_spinbox_changed)

        self.set_value(default)

    def value(self) -> float:
        return self.spinbox.value()

    def set_value(self, value: float) -> None:
        self.slider.blockSignals(True)
        self.spinbox.blockSignals(True)
        self.slider.setValue(round(value * FLOAT_SCALE))
        self.spinbox.setValue(value)
        self.slider.blockSignals(False)
        self.spinbox.blockSignals(False)

    def reset(self) -> None:
        self.set_value(self._default)
        if self.changed is not None:
            self.changed()

    def _on_slider_changed(self, raw: int) -> None:
        self.spinbox.blockSignals(True)
        self.spinbox.setValue(raw / FLOAT_SCALE)
        self.spinbox.blockSignals(False)
        if self.changed is not None:
            self.changed()

    def _on_spinbox_changed(self, value: float) -> None:
        self.slider.blockSignals(True)
        self.slider.setValue(round(value * FLOAT_SCALE))
        self.slider.blockSignals(False)
        if self.changed is not None:
            self.changed()


class _MaskColorRow(QWidget):
    """One color-to-match row: a swatch (click for a color dialog), a
    toggle to pick the color from the preview, and a remove button. A row
    can be empty (no color chosen yet), which the mask ignores."""

    swatch_clicked = Signal()
    pick_toggled = Signal(bool)
    remove_clicked = Signal()

    def __init__(self, color: str | None, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)

        self.swatch = QPushButton(self)
        self.swatch.setFixedSize(SWATCH_SIZE, SWATCH_SIZE)
        self.swatch.setAccessibleDescription("Open a color picker to choose this color")
        self.swatch.clicked.connect(self.swatch_clicked)
        layout.addWidget(self.swatch)

        self.pick_button = QPushButton("Pick Color From Preview", self)
        self.pick_button.setCheckable(True)
        self.pick_button.setAccessibleDescription(
            "Then click a pixel in the preview image to use its color"
        )
        self.pick_button.toggled.connect(self.pick_toggled)
        layout.addWidget(self.pick_button)

        self.remove_button = QPushButton("Remove Color", self)
        self.remove_button.setStyleSheet("color: #C62828;")
        self.remove_button.clicked.connect(self.remove_clicked)
        layout.addWidget(self.remove_button)

        layout.addStretch()

        self.color: str | None = None
        self._number = 1
        self.set_color(color)

    def set_color(self, hex_color: str | None) -> None:
        self.color = hex_color
        if hex_color is None:
            self.swatch.setText("No color\nselected")
            self.swatch.setStyleSheet("font-size: 8pt; border: 1px solid #666;")
        else:
            self.swatch.setText("")
            self.swatch.setStyleSheet(f"background-color: {hex_color}; border: 1px solid #666;")
        self._update_accessible_names()

    def set_number(self, number: int) -> None:
        self._number = number
        self._update_accessible_names()

    def _update_accessible_names(self) -> None:
        # Every row's buttons share the same visible text, so the number
        # is what lets a screen reader tell the rows apart.
        number = self._number
        state = self.color if self.color is not None else "no color selected"
        self.swatch.setAccessibleName(f"Color {number}, {state}")
        self.pick_button.setAccessibleName(f"Pick color {number} from preview")
        self.remove_button.setAccessibleName(f"Remove color {number}")


class ImageProcessingDialog(QDialog):
    def __init__(
        self,
        area_name: str,
        region: QRect | None,
        settings: ImageProcessingSettings,
        tts_service: TtsService,
        read_options: ReadOptions | None,
        parent: QWidget | None = None,
    ) -> None:
        """read_options: the area's own read settings, used by Read Current
        Preview; None (no OCR engine available) disables that button."""
        super().__init__(parent)
        self.setWindowTitle(f"Image Processing for: {area_name}")
        window_memory.remember(self, "image_processing")

        self._tts_service = tts_service
        # The preview image is already processed, so Read Current Preview
        # must not process it a second time.
        self._read_options = replace(read_options, preprocess=None) if read_options is not None else None
        self._settings = replace(settings)
        self._color_rows: list[_MaskColorRow] = []
        self._picking_row: _MaskColorRow | None = None

        self._original_image: Image.Image | None = None
        if region is not None and region.width() > 0 and region.height() > 0:
            bbox = (region.x(), region.y(), region.x() + region.width(), region.y() + region.height())
            self._original_image = capture_region(bbox)

        self._showing_original = False
        self._current_display_image: Image.Image | None = None
        self._refresh_timer = QTimer(self)
        self._refresh_timer.setSingleShot(True)
        self._refresh_timer.timeout.connect(self._refresh_preview)

        root = QVBoxLayout(self)

        body = QHBoxLayout()
        body.addWidget(self._build_preview(), 1)

        controls = QWidget(self)
        controls_layout = QVBoxLayout(controls)
        controls_layout.setContentsMargins(0, 0, 0, 0)

        tabs = self._tabs = QTabWidget(controls)
        tabs.addTab(self._build_adjustments_tab(), "Adjustments")
        tabs.addTab(self._build_color_mask_tab(), "Color Mask")
        tabs.addTab(self._build_presets_tab(), "Presets")
        controls_layout.addWidget(tabs)

        # Stretch 0 and top-aligned: the controls stay at their natural size
        # in both directions when the dialog is resized (a plain stretch of
        # 0 alone would still let a QHBoxLayout stretch it to the row's full
        # height) - only the preview (stretch 1, above) grows into the extra
        # space.
        body.addWidget(controls, 0, Qt.AlignmentFlag.AlignTop)

        root.addLayout(body, 1)

        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Cancel, self)
        apply_button = self._apply_button = buttons.addButton("Apply", QDialogButtonBox.ButtonRole.AcceptRole)
        apply_button.setAccessibleDescription("Save these image processing settings for this area")
        buttons.rejected.connect(self.reject)
        buttons.accepted.connect(self.accept)
        root.addWidget(buttons)

        self._refresh_preview()

    # -- preview -----------------------------------------------------

    def _build_preview(self) -> QWidget:
        column = QWidget(self)
        layout = QVBoxLayout(column)
        layout.setContentsMargins(0, 0, 0, 0)

        self._preview_label = PanZoomLabel()
        self._preview_label.setFixedSize(PREVIEW_SIZE, PREVIEW_SIZE)
        self._preview_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._preview_label.setWordWrap(True)
        self._preview_label.setStyleSheet("background-color: #202020; color: white;")
        self._preview_label.clicked_at.connect(self._on_preview_clicked)
        self._preview_label.hovered_at.connect(self._on_preview_hovered)
        self._preview_label.hover_left.connect(self._on_preview_hover_left)
        self._preview_label.zoom_requested.connect(self._on_preview_wheel_zoomed)

        self._magnifier = _MagnifierWindow(self)

        self._preview_scroll = QScrollArea(column)
        # A minimum, not a fixed size: QScrollArea already defaults to an
        # Expanding size policy, so it grows to fill whatever extra space
        # resizing the dialog gives this column, instead of staying pinned
        # at PREVIEW_SIZE like the controls on the other side do.
        self._preview_scroll.setMinimumSize(PREVIEW_SIZE, PREVIEW_SIZE)
        self._preview_scroll.setWidgetResizable(False)
        self._preview_scroll.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._preview_scroll.setStyleSheet("border: 1px solid #444;")
        self._preview_scroll.setWidget(self._preview_label)
        # Zoomed in past the viewport, the image can be panned either by the
        # scroll area's own scrollbars (keyboard-accessible) or by
        # click-dragging directly on the image itself (see PanZoomLabel).
        self._preview_label.set_scroll_area(self._preview_scroll)
        layout.addWidget(self._preview_scroll, 1)

        zoom_row = QHBoxLayout()
        zoom_row.addWidget(QLabel("Zoom:", column))

        self._zoom_slider = QSlider(Qt.Orientation.Horizontal, column)
        self._zoom_slider.setRange(ZOOM_MIN, ZOOM_MAX)
        self._zoom_slider.setValue(ZOOM_DEFAULT)
        self._zoom_slider.setAccessibleName("Preview zoom")
        self._zoom_slider.valueChanged.connect(self._on_zoom_slider_changed)
        zoom_row.addWidget(self._zoom_slider, 1)

        self._zoom_spinbox = QSpinBox(column)
        self._zoom_spinbox.setRange(ZOOM_MIN, ZOOM_MAX)
        self._zoom_spinbox.setValue(ZOOM_DEFAULT)
        self._zoom_spinbox.setSuffix("%")
        self._zoom_spinbox.setAccessibleName("Preview zoom percent")
        self._zoom_spinbox.valueChanged.connect(self._on_zoom_spinbox_changed)
        zoom_row.addWidget(self._zoom_spinbox)

        layout.addLayout(zoom_row)

        self._original_toggle = QCheckBox("Show Original (Unprocessed)", column)
        self._original_toggle.setAccessibleDescription("Toggle between the processed preview and the original screenshot")
        self._original_toggle.toggled.connect(self._on_toggle_original)

        self._read_button = QPushButton("Read Current Preview", column)
        self._read_button.setAccessibleDescription(
            "Run OCR on the preview image as currently shown and speak the result"
        )
        self._read_button.setEnabled(self._original_image is not None and self._read_options is not None)
        self._read_button.clicked.connect(self._on_read_current_preview)

        original_row = QHBoxLayout()
        original_row.addWidget(self._original_toggle)
        original_row.addWidget(self._read_button)
        original_row.addStretch()
        layout.addLayout(original_row)

        return column

    def _on_toggle_original(self, checked: bool) -> None:
        self._showing_original = checked
        self._refresh_preview()

    def _on_zoom_slider_changed(self, value: int) -> None:
        self._zoom_spinbox.blockSignals(True)
        self._zoom_spinbox.setValue(value)
        self._zoom_spinbox.blockSignals(False)
        self._render_at_zoom()

    def _on_zoom_spinbox_changed(self, value: int) -> None:
        self._zoom_slider.blockSignals(True)
        self._zoom_slider.setValue(value)
        self._zoom_slider.blockSignals(False)
        self._render_at_zoom()

    def _on_preview_wheel_zoomed(self, angle_delta: int, local_pos: QPoint) -> None:
        old_pixmap = self._preview_label.pixmap()
        if old_pixmap is None or old_pixmap.isNull() or old_pixmap.width() == 0 or old_pixmap.height() == 0:
            return

        h_bar = self._preview_scroll.horizontalScrollBar()
        v_bar = self._preview_scroll.verticalScrollBar()

        # Keep the pixel under the cursor stationary on screen across the
        # zoom change, same as most image viewers, instead of always
        # zooming from the top-left corner.
        image_fraction_x = local_pos.x() / old_pixmap.width()
        image_fraction_y = local_pos.y() / old_pixmap.height()
        viewport_x = local_pos.x() - h_bar.value()
        viewport_y = local_pos.y() - v_bar.value()

        step = 10 if angle_delta > 0 else -10
        self._zoom_spinbox.setValue(max(ZOOM_MIN, min(ZOOM_MAX, self._zoom_spinbox.value() + step)))

        new_pixmap = self._preview_label.pixmap()
        if new_pixmap is None or new_pixmap.isNull():
            return

        h_bar.setValue(round(image_fraction_x * new_pixmap.width() - viewport_x))
        v_bar.setValue(round(image_fraction_y * new_pixmap.height() - viewport_y))

    def _refresh_preview(self) -> None:
        self._settings = self._current_settings()

        if self._original_image is None:
            self._current_display_image = None
            self._preview_label.setFixedSize(PREVIEW_SIZE, PREVIEW_SIZE)
            self._preview_label.setPixmap(QPixmap())
            self._preview_label.setText("Area Not Processed\n\n(no image)")
            return

        self._current_display_image = self._display_image(self._settings)
        self._render_at_zoom()

    def _display_image(self, settings: ImageProcessingSettings) -> Image.Image:
        # While picking a mask color, show the image the mask itself sees
        # (unmasked), so the user can see what they're clicking and the
        # sampled color is one the mask can actually match.
        if self._picking_row is not None:
            return mask_input_image(self._original_image, settings)
        if self._showing_original:
            return self._original_image
        return process_image(self._original_image, settings)

    def _render_at_zoom(self) -> None:
        if self._current_display_image is None:
            return

        zoom = self._zoom_spinbox.value() / 100.0
        width = max(1, round(self._current_display_image.width * zoom))
        height = max(1, round(self._current_display_image.height * zoom))
        pixmap = _pil_to_qpixmap(self._current_display_image).scaled(
            width, height, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation
        )
        self._preview_label.setText("")
        self._preview_label.setFixedSize(pixmap.size())
        self._preview_label.setPixmap(pixmap)

    def _on_setting_changed(self) -> None:
        # Editing anything while the original is shown would otherwise look
        # like the edit did nothing, so switch back to the processed view.
        if self._original_toggle.isChecked():
            self._original_toggle.setChecked(False)
        self._refresh_timer.start(DEBOUNCE_MS)

    def _on_read_current_preview(self) -> None:
        if self._original_image is None or self._read_options is None:
            return

        # Rebuilt here rather than reusing _current_display_image, which can
        # lag a slider change by up to DEBOUNCE_MS.
        image = self._display_image(self._current_settings())

        try:
            read_image(image, self._tts_service, self._read_options)
        except Exception as error:
            logging.error("Image processing: the test read failed: %s", error)

    # -- adjustments tab ----------------------------------------------

    def _build_adjustments_tab(self) -> QWidget:
        column = QWidget(self)
        layout = QVBoxLayout(column)
        layout.setContentsMargins(0, 0, 0, 0)

        defaults = ImageProcessingSettings()

        # A stretch after every row spreads the rows evenly over the tab's
        # full height (set by the taller Color Mask tab) and keeps
        # "Reset All Sliders" pinned to the bottom.
        self._brightness = self._add_slider(layout, "Brightness", 0.1, 2.0, defaults.brightness, self._settings.brightness)
        layout.addStretch()
        self._contrast = self._add_slider(layout, "Contrast", 0.1, 2.0, defaults.contrast, self._settings.contrast)
        layout.addStretch()
        self._saturation = self._add_slider(layout, "Saturation", 0.1, 2.0, defaults.saturation, self._settings.saturation)
        layout.addStretch()
        self._sharpness = self._add_slider(layout, "Sharpness", 0.1, 2.0, defaults.sharpness, self._settings.sharpness)
        layout.addStretch()
        self._exposure = self._add_slider(layout, "Exposure", 0.1, 2.0, defaults.exposure, self._settings.exposure)
        layout.addStretch()
        self._hue = self._add_slider(layout, "Hue", -1.0, 1.0, defaults.hue, self._settings.hue)
        layout.addStretch()

        threshold_row = QHBoxLayout()
        self._threshold_enabled = QCheckBox("Threshold", column)
        self._threshold_enabled.setChecked(self._settings.threshold_enabled)
        self._threshold_enabled.toggled.connect(self._on_threshold_enabled_changed)
        threshold_row.addWidget(self._threshold_enabled)

        self._threshold_slider = QSlider(Qt.Orientation.Horizontal, column)
        self._threshold_slider.setRange(0, 255)
        self._threshold_slider.setValue(self._settings.threshold)
        self._threshold_slider.setAccessibleName("Threshold")
        self._threshold_slider.valueChanged.connect(self._on_threshold_slider_changed)
        threshold_row.addWidget(self._threshold_slider, 1)

        self._threshold_spinbox = QSpinBox(column)
        self._threshold_spinbox.setRange(0, 255)
        self._threshold_spinbox.setValue(self._settings.threshold)
        self._threshold_spinbox.setAccessibleName("Threshold value")
        self._threshold_spinbox.valueChanged.connect(self._on_threshold_spinbox_changed)
        threshold_row.addWidget(self._threshold_spinbox)

        threshold_reset = QPushButton("Reset", column)
        threshold_reset.setAccessibleDescription("Reset threshold to default")
        threshold_reset.clicked.connect(self._reset_threshold)
        threshold_row.addWidget(threshold_reset)

        layout.addLayout(threshold_row)
        self._on_threshold_enabled_changed(self._threshold_enabled.isChecked())
        layout.addStretch()

        bottom = QHBoxLayout()
        reset_all = QPushButton("Reset All Sliders", column)
        reset_all.clicked.connect(self._reset_adjustments)
        bottom.addWidget(reset_all)
        save_preset = QPushButton("Save Preset...", column)
        save_preset.setAccessibleDescription("Save these settings, the color mask too, as a preset any area can use")
        save_preset.clicked.connect(self._on_save_preset)
        bottom.addWidget(save_preset)
        layout.addLayout(bottom)

        return column

    # -- presets tab ---------------------------------------------------

    def _build_presets_tab(self) -> QWidget:
        column = QWidget(self)
        layout = QVBoxLayout(column)
        layout.setContentsMargins(0, 0, 0, 0)
        note = QLabel("Press a preset to use its settings. Save one with Save Preset on the Adjustments tab.", column)
        note.setWordWrap(True)
        layout.addWidget(note)
        self._presets_layout = QVBoxLayout()
        layout.addLayout(self._presets_layout)
        layout.addStretch()
        self._fill_presets()
        return column

    def _fill_presets(self) -> None:
        while self._presets_layout.count():
            item = self._presets_layout.takeAt(0)
            widget = item.widget()
            if widget is not None:
                widget.deleteLater()
        presets = image_presets.load()
        if not presets:
            empty = QLabel("No presets saved yet.", self)
            empty.setStyleSheet("color: #777777;")
            self._presets_layout.addWidget(empty)
            return
        for name in presets:
            row = QWidget(self)
            row_layout = QHBoxLayout(row)
            row_layout.setContentsMargins(0, 0, 0, 0)
            use = QPushButton(name, row)
            use.setAccessibleName(f"Use preset {name}")
            use.setAccessibleDescription("Set the sliders and the color mask to this preset")
            use.clicked.connect(lambda _checked=False, name=name: self._on_use_preset(name))
            row_layout.addWidget(use, 1)
            remove = QPushButton("Delete", row)
            remove.setStyleSheet(DANGER_BUTTON_STYLE)
            remove.setAccessibleName(f"Delete preset {name}")
            remove.clicked.connect(lambda _checked=False, name=name: self._on_delete_preset(name))
            row_layout.addWidget(remove)
            self._presets_layout.addWidget(row)

    def _on_save_preset(self) -> None:
        presets = image_presets.load()
        name, accepted = QInputDialog.getText(self, "Save Preset", "Name of the preset:")
        name = name.strip()
        if not accepted or not name:
            return
        if name in presets:
            answer = QMessageBox.question(
                self,
                "Save Preset",
                f"A preset called {name} exists.\n\nReplace it?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if answer != QMessageBox.StandardButton.Yes:
                return
        try:
            image_presets.save(name, self._current_settings())
        except OSError as error:
            QMessageBox.critical(self, "Save Preset", f"Couldn't save the preset:\n{error}")
            return
        self._fill_presets()
        QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, f"Preset {name} saved. It is on the Presets tab."))

    def _on_use_preset(self, name: str) -> None:
        settings = image_presets.load().get(name)
        if settings is not None:
            self._load_settings(settings)

    def _on_delete_preset(self, name: str) -> None:
        answer = QMessageBox.question(
            self,
            "Delete Preset",
            f"Delete the preset {name}?\nThis can't be undone.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        # The button with the focus is about to go: the focus moves to the tabs, which stay.
        self._tabs.tabBar().setFocus()
        image_presets.delete(name)
        self._fill_presets()

    def _load_settings(self, settings: ImageProcessingSettings) -> None:
        """Puts every control to these settings (a preset's)."""
        self._stop_picking()
        self._brightness.set_value(settings.brightness)
        self._contrast.set_value(settings.contrast)
        self._saturation.set_value(settings.saturation)
        self._sharpness.set_value(settings.sharpness)
        self._exposure.set_value(settings.exposure)
        self._hue.set_value(settings.hue)
        self._threshold_enabled.setChecked(settings.threshold_enabled)
        self._threshold_slider.setValue(settings.threshold)
        self._threshold_spinbox.setValue(settings.threshold)
        self._color_mask_enabled.setChecked(settings.color_mask_enabled)
        for row in self._color_rows[1:]:
            row.deleteLater()
        del self._color_rows[1:]
        colors = settings.color_mask_colors or [None]
        self._color_rows[0].set_color(colors[0])
        for color in colors[1:]:
            self._add_color_row(color)
        self._update_color_rows()
        self._tolerance_slider.setValue(settings.color_mask_tolerance)
        self._tolerance_spinbox.setValue(settings.color_mask_tolerance)
        self._keep_radio.setChecked(not settings.color_mask_invert)
        self._remove_radio.setChecked(settings.color_mask_invert)
        self._set_fill_color(fill_color_hex(settings.color_mask_background))
        self._position_combo.setCurrentIndex(0 if settings.color_mask_position == "after" else 1)
        self._on_setting_changed()

    def _add_slider(
        self, layout: QVBoxLayout, label: str, minimum: float, maximum: float, default: float, initial: float
    ) -> _FloatSliderRow:
        row = _FloatSliderRow(label, minimum, maximum, default, self)
        row.set_value(initial)
        row.changed = self._on_setting_changed
        layout.addWidget(row)
        return row

    def _on_threshold_enabled_changed(self, checked: bool) -> None:
        self._threshold_slider.setEnabled(checked)
        self._threshold_spinbox.setEnabled(checked)
        self._on_setting_changed()

    def _on_threshold_slider_changed(self, value: int) -> None:
        self._threshold_spinbox.blockSignals(True)
        self._threshold_spinbox.setValue(value)
        self._threshold_spinbox.blockSignals(False)
        self._on_setting_changed()

    def _on_threshold_spinbox_changed(self, value: int) -> None:
        self._threshold_slider.blockSignals(True)
        self._threshold_slider.setValue(value)
        self._threshold_slider.blockSignals(False)
        self._on_setting_changed()

    def _reset_threshold(self) -> None:
        defaults = ImageProcessingSettings()
        self._threshold_enabled.setChecked(defaults.threshold_enabled)
        self._threshold_slider.setValue(defaults.threshold)
        self._threshold_spinbox.setValue(defaults.threshold)
        self._on_setting_changed()

    def _reset_adjustments(self) -> None:
        self._brightness.reset()
        self._contrast.reset()
        self._saturation.reset()
        self._sharpness.reset()
        self._exposure.reset()
        self._hue.reset()
        self._reset_threshold()

    # -- color mask tab -------------------------------------------------

    def _build_color_mask_tab(self) -> QWidget:
        column = QWidget(self)
        layout = QVBoxLayout(column)
        layout.setContentsMargins(0, 0, 0, 0)

        self._color_mask_enabled = QCheckBox("Enable Color Mask", column)
        self._color_mask_enabled.setAccessibleDescription(
            "Match pixels by color, then either keep only those pixels or remove them"
        )
        self._color_mask_enabled.setChecked(self._settings.color_mask_enabled)
        self._color_mask_enabled.toggled.connect(self._on_color_mask_enabled_changed)
        layout.addWidget(self._color_mask_enabled)

        # Everything below the checkbox, so it can be greyed out as one
        # block while the mask is off.
        self._mask_controls = QWidget(column)
        controls_layout = QVBoxLayout(self._mask_controls)
        controls_layout.setContentsMargins(0, 0, 0, 0)
        layout.addWidget(self._mask_controls)

        # -- colors to match --
        match_group = QGroupBox("Colors to match", self._mask_controls)
        match_layout = QVBoxLayout(match_group)

        self._color_rows_layout = QVBoxLayout()
        match_layout.addLayout(self._color_rows_layout)
        for color in self._settings.color_mask_colors or [None]:
            self._add_color_row(color)

        add_row = QHBoxLayout()
        self._add_color_button = QPushButton("+ Add Color", match_group)
        self._add_color_button.setAccessibleName("Add color")
        self._add_color_button.setAccessibleDescription("Add another empty color row")
        self._add_color_button.clicked.connect(self._on_add_color)
        add_row.addWidget(self._add_color_button)
        add_row.addStretch()
        match_layout.addLayout(add_row)

        tolerance_row = QHBoxLayout()
        tolerance_row.addWidget(QLabel("Tolerance:", match_group))

        self._tolerance_slider = QSlider(Qt.Orientation.Horizontal, match_group)
        self._tolerance_slider.setRange(1, 50)
        self._tolerance_slider.setValue(self._settings.color_mask_tolerance)
        self._tolerance_slider.setAccessibleName("Color mask tolerance")
        self._tolerance_slider.valueChanged.connect(self._on_tolerance_slider_changed)
        tolerance_row.addWidget(self._tolerance_slider, 1)

        self._tolerance_spinbox = QSpinBox(match_group)
        self._tolerance_spinbox.setRange(1, 50)
        self._tolerance_spinbox.setValue(self._settings.color_mask_tolerance)
        self._tolerance_spinbox.setAccessibleName("Color mask tolerance value")
        self._tolerance_spinbox.valueChanged.connect(self._on_tolerance_spinbox_changed)
        tolerance_row.addWidget(self._tolerance_spinbox)

        match_layout.addLayout(tolerance_row)

        self._keep_radio = QRadioButton("Keep Only Selected Colors", match_group)
        self._keep_radio.setAccessibleDescription(
            "Pixels matching any of the colors stay, everything else becomes the background color"
        )
        self._remove_radio = QRadioButton("Remove Selected Colors", match_group)
        self._remove_radio.setAccessibleDescription(
            "Pixels matching any of the colors are replaced, everything else stays"
        )
        self._remove_radio.setChecked(self._settings.color_mask_invert)
        self._keep_radio.setChecked(not self._settings.color_mask_invert)
        # toggled fires on both radios whenever the choice flips, so one
        # connection is enough.
        self._remove_radio.toggled.connect(self._on_mask_mode_changed)
        match_layout.addWidget(self._keep_radio)
        match_layout.addWidget(self._remove_radio)

        controls_layout.addWidget(match_group)

        # -- fill --
        fill_group = QGroupBox("Fill", self._mask_controls)
        fill_row = QHBoxLayout(fill_group)

        self._fill_label = QLabel(fill_group)
        fill_row.addWidget(self._fill_label)

        self._fill_swatch = QPushButton(fill_group)
        self._fill_swatch.setFixedSize(32, 24)
        self._fill_swatch.setAccessibleName("Fill color")
        self._fill_swatch.setAccessibleDescription("Open a color picker to choose the fill color")
        self._fill_swatch.clicked.connect(self._pick_fill_color)
        fill_row.addWidget(self._fill_swatch)

        self._fill_black_button = QPushButton("Black", fill_group)
        self._fill_black_button.setAccessibleDescription("Set the fill color to black")
        self._fill_black_button.clicked.connect(lambda: self._on_fill_preset("#000000"))
        fill_row.addWidget(self._fill_black_button)

        self._fill_white_button = QPushButton("White", fill_group)
        self._fill_white_button.setAccessibleDescription("Set the fill color to white")
        self._fill_white_button.clicked.connect(lambda: self._on_fill_preset("#FFFFFF"))
        fill_row.addWidget(self._fill_white_button)

        fill_row.addStretch()
        self._set_fill_color(fill_color_hex(self._settings.color_mask_background))
        self._update_fill_label()

        controls_layout.addWidget(fill_group)

        # -- order --
        order_group = QGroupBox("Order", self._mask_controls)
        order_row = QHBoxLayout(order_group)
        order_row.addWidget(QLabel("Apply mask:", order_group))
        self._position_combo = QComboBox(order_group)
        self._position_combo.addItem("After other adjustments", "after")
        self._position_combo.addItem("Before other adjustments", "before")
        self._position_combo.setCurrentIndex(0 if self._settings.color_mask_position == "after" else 1)
        self._position_combo.setAccessibleName("Apply mask")
        self._position_combo.currentIndexChanged.connect(self._on_setting_changed)
        order_row.addWidget(self._position_combo)
        order_row.addStretch()

        controls_layout.addWidget(order_group)

        self._mask_controls.setEnabled(self._color_mask_enabled.isChecked())

        self._reset_mask_button = QPushButton("Reset Color Mask", column)
        self._reset_mask_button.clicked.connect(self._reset_color_mask)
        layout.addWidget(self._reset_mask_button)

        layout.addStretch()
        self._update_color_rows()
        return column

    def _on_color_mask_enabled_changed(self, checked: bool) -> None:
        if not checked:
            self._stop_picking()
        self._mask_controls.setEnabled(checked)
        self._on_setting_changed()

    # -- color rows --

    def _add_color_row(self, color: str | None) -> _MaskColorRow:
        row = _MaskColorRow(color)
        row.swatch_clicked.connect(lambda: self._on_row_swatch_clicked(row))
        row.pick_toggled.connect(lambda checked: self._on_row_pick_toggled(row, checked))
        row.remove_clicked.connect(lambda: self._on_row_remove_clicked(row))
        self._color_rows_layout.addWidget(row)
        self._color_rows.append(row)
        return row

    def _on_add_color(self) -> None:
        row = self._add_color_row(None)
        self._update_color_rows()
        row.pick_button.setFocus()

    def _on_row_remove_clicked(self, row: _MaskColorRow) -> None:
        if row is self._picking_row:
            self._stop_picking()

        if len(self._color_rows) == 1:
            # Always keep one row so there's something to pick into;
            # removing the last one just clears it.
            row.set_color(None)
        else:
            index = self._color_rows.index(row)
            self._color_rows.remove(row)
            row.deleteLater()
            self._color_rows[min(index, len(self._color_rows) - 1)].pick_button.setFocus()

        self._update_color_rows()
        self._on_setting_changed()

    def _on_row_swatch_clicked(self, row: _MaskColorRow) -> None:
        initial = QColor(row.color) if row.color else QColor("#FFFFFF")
        color = QColorDialog.getColor(initial, self, "Choose Color to Match")
        if color.isValid():
            row.set_color(color.name().upper())
            self._on_setting_changed()

    def _on_row_pick_toggled(self, row: _MaskColorRow, checked: bool) -> None:
        if checked:
            previous = self._picking_row
            self._picking_row = row
            if previous is not None and previous is not row:
                previous.pick_button.setChecked(False)
        elif row is self._picking_row:
            self._picking_row = None
        else:
            return

        picking = self._picking_row is not None
        self._preview_label.set_idle_cursor(Qt.CursorShape.CrossCursor if picking else Qt.CursorShape.OpenHandCursor)
        if not picking:
            self._magnifier.hide()
        # Immediate rather than debounced: the preview should switch
        # between masked and unmasked the moment picking starts or stops.
        self._refresh_preview()

    def _stop_picking(self) -> None:
        if self._picking_row is not None:
            self._picking_row.pick_button.setChecked(False)

    def _update_color_rows(self) -> None:
        for number, row in enumerate(self._color_rows, start=1):
            row.set_number(number)

        # Rows added after the tab was built would otherwise land at the
        # end of the Tab chain instead of where they appear on screen.
        chain: list[QWidget] = [self._color_mask_enabled]
        for row in self._color_rows:
            chain += [row.swatch, row.pick_button, row.remove_button]
        chain += [
            self._add_color_button,
            self._tolerance_slider,
            self._tolerance_spinbox,
            self._keep_radio,
            self._remove_radio,
            self._fill_swatch,
            self._fill_black_button,
            self._fill_white_button,
            self._position_combo,
            self._reset_mask_button,
        ]
        for first, second in zip(chain, chain[1:]):
            QWidget.setTabOrder(first, second)

    def _on_mask_mode_changed(self) -> None:
        self._update_fill_label()
        self._on_setting_changed()

    def _update_fill_label(self) -> None:
        self._fill_label.setText(
            "Replace Selected Colors With:" if self._remove_radio.isChecked() else "Background Color:"
        )

    def _pick_fill_color(self) -> None:
        color = QColorDialog.getColor(QColor(self._fill_color), self, "Choose Fill Color")
        if color.isValid():
            self._on_fill_preset(color.name().upper())

    def _on_fill_preset(self, hex_color: str) -> None:
        self._set_fill_color(hex_color)
        self._on_setting_changed()

    def _set_fill_color(self, hex_color: str) -> None:
        self._fill_color = hex_color
        self._fill_swatch.setStyleSheet(f"background-color: {hex_color}; border: 1px solid #666;")

    def _source_pixel_at(self, pos: QPoint) -> tuple[int, int] | None:
        """Map a click/hover position on the preview label (widget-local
        pixels) back to the matching pixel in self._current_display_image,
        or None if it's outside the currently displayed image."""
        if self._current_display_image is None:
            return None

        pixmap = self._preview_label.pixmap()
        if pixmap is None or pixmap.isNull():
            return None

        # The label is always sized to exactly match the currently displayed
        # (possibly zoomed) pixmap, so a position's widget-local coordinates
        # map straight onto it - no centering offset to account for.
        x, y = pos.x(), pos.y()
        if not (0 <= x < pixmap.width() and 0 <= y < pixmap.height()):
            return None

        scale_x = self._current_display_image.width / pixmap.width()
        scale_y = self._current_display_image.height / pixmap.height()
        return int(x * scale_x), int(y * scale_y)

    def _on_preview_clicked(self, pos: QPoint) -> None:
        if self._picking_row is None:
            return

        source_pixel = self._source_pixel_at(pos)
        if source_pixel is None:
            return

        # While picking, the display image is the mask's own input (see
        # _display_image), so this is exactly the color the mask will test.
        r, g, b = self._current_display_image.convert("RGB").getpixel(source_pixel)
        row = self._picking_row
        row.set_color(f"#{r:02X}{g:02X}{b:02X}")
        self._stop_picking()
        self._on_setting_changed()

    def _on_preview_hovered(self, pos: QPoint) -> None:
        if self._picking_row is None:
            return

        source_pixel = self._source_pixel_at(pos)
        if source_pixel is None:
            self._magnifier.hide()
            return

        self._magnifier.show_at(self._current_display_image, *source_pixel, QCursor.pos())

    def _on_preview_hover_left(self) -> None:
        self._magnifier.hide()

    def _on_tolerance_slider_changed(self, value: int) -> None:
        self._tolerance_spinbox.blockSignals(True)
        self._tolerance_spinbox.setValue(value)
        self._tolerance_spinbox.blockSignals(False)
        self._on_setting_changed()

    def _on_tolerance_spinbox_changed(self, value: int) -> None:
        self._tolerance_slider.blockSignals(True)
        self._tolerance_slider.setValue(value)
        self._tolerance_slider.blockSignals(False)
        self._on_setting_changed()

    def _reset_color_mask(self) -> None:
        defaults = ImageProcessingSettings()
        self._stop_picking()
        self._color_mask_enabled.setChecked(defaults.color_mask_enabled)
        for row in self._color_rows[1:]:
            row.deleteLater()
        del self._color_rows[1:]
        self._color_rows[0].set_color(None)
        self._update_color_rows()
        self._tolerance_slider.setValue(defaults.color_mask_tolerance)
        self._tolerance_spinbox.setValue(defaults.color_mask_tolerance)
        self._keep_radio.setChecked(not defaults.color_mask_invert)
        self._remove_radio.setChecked(defaults.color_mask_invert)
        self._set_fill_color(defaults.color_mask_background)
        self._position_combo.setCurrentIndex(0)
        self._on_setting_changed()

    # -- settings in/out --------------------------------------------

    def _current_settings(self) -> ImageProcessingSettings:
        return ImageProcessingSettings(
            brightness=self._brightness.value(),
            contrast=self._contrast.value(),
            saturation=self._saturation.value(),
            sharpness=self._sharpness.value(),
            exposure=self._exposure.value(),
            hue=self._hue.value(),
            threshold=self._threshold_spinbox.value(),
            threshold_enabled=self._threshold_enabled.isChecked(),
            color_mask_enabled=self._color_mask_enabled.isChecked(),
            color_mask_colors=[row.color for row in self._color_rows if row.color is not None],
            color_mask_tolerance=self._tolerance_spinbox.value(),
            color_mask_background=self._fill_color,
            color_mask_position=self._position_combo.currentData(),
            color_mask_invert=self._remove_radio.isChecked(),
        )

    def result_settings(self) -> ImageProcessingSettings:
        return self._settings


def _pil_to_qpixmap(image: Image.Image) -> QPixmap:
    rgb = image.convert("RGB")
    data = rgb.tobytes("raw", "RGB")
    qimage = QImage(data, rgb.width, rgb.height, rgb.width * 3, QImage.Format.Format_RGB888)
    return QPixmap.fromImage(qimage)

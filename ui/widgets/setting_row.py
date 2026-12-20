"""A setting that is changed with a slider or a number box, which move together."""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QDoubleSpinBox, QHBoxLayout, QLabel, QSlider, QVBoxLayout, QWidget

from ui.constants import SECONDARY_TEXT_STYLE

# How wide the setting's name is, so the sliders of settings under each other line up.
LABEL_WIDTH = 150


class SettingRow(QWidget):
    """One setting on one line: a name, a slider and a number box that move
    together. What it does is its tooltip, and what screen readers are told."""

    def __init__(
        self,
        title: str,
        explanation: str,
        minimum: float,
        maximum: float,
        default: float,
        decimals: int,
        parent: QWidget,
        suffix: str = "",
        step: float | None = None,
        page_step: float | None = None,
    ) -> None:
        super().__init__(parent)
        self.default = default
        self._scale = 10**decimals
        self._syncing = False
        self._description = f"{explanation} Normal is {default:g}."
        self.setToolTip(self._description)

        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)
        row = QHBoxLayout()
        row.setContentsMargins(0, 0, 0, 0)
        outer.addLayout(row)
        label = QLabel(title, self)
        label.setMinimumWidth(LABEL_WIDTH)
        row.addWidget(label)
        self._slider = QSlider(Qt.Orientation.Horizontal, self)
        self._slider.setRange(round(minimum * self._scale), round(maximum * self._scale))
        if step is None:
            step = 0.01 if decimals >= 2 else 0.5
        self._slider.setSingleStep(max(1, round(step * self._scale)))
        self._slider.setPageStep(max(1, round((page_step if page_step is not None else step * 10) * self._scale)))
        self._slider.setAccessibleName(f"{title} slider")
        self._slider.setAccessibleDescription(self._description)
        row.addWidget(self._slider, 1)
        self._spin = QDoubleSpinBox(self)
        self._spin.setRange(minimum, maximum)
        self._spin.setDecimals(decimals)
        self._spin.setSingleStep(step)
        self._spin.setSuffix(suffix)
        self._spin.setAccessibleName(title)
        self._spin.setAccessibleDescription(self._description)
        row.addWidget(self._spin)
        self._note = QLabel(self._description, self)
        self._note.setStyleSheet(SECONDARY_TEXT_STYLE)
        self._note.setContentsMargins(LABEL_WIDTH + row.spacing(), 0, 0, 0)
        outer.addWidget(self._note)

        self._slider.valueChanged.connect(self._from_slider)
        self._spin.valueChanged.connect(self._from_spin)
        self.set_value(default)

    def value(self) -> float:
        return self._spin.value()

    def set_value(self, value: float) -> None:
        self._spin.setValue(value)

    def _from_slider(self, position: int) -> None:
        if not self._syncing:
            self._syncing = True
            self._spin.setValue(position / self._scale)
            self._syncing = False

    def _from_spin(self, value: float) -> None:
        if not self._syncing:
            self._syncing = True
            self._slider.setValue(round(value * self._scale))
            self._syncing = False

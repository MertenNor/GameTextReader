"""A slider with steps (ticks under it) and the value written to its right, like "80%". It only shows and asks."""
from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import QHBoxLayout, QLabel, QSlider, QWidget


class StepSlider(QWidget):
    # The value changed (by the user, or by set_value).
    value_changed = Signal(int)

    def __init__(
        self, minimum: int, maximum: int, step: int, tick_every: int, parent: QWidget, suffix: str = "", name: str = ""
    ) -> None:
        super().__init__(parent)
        self._suffix = suffix
        row = QHBoxLayout(self)
        row.setContentsMargins(0, 0, 0, 0)
        self._slider = QSlider(Qt.Orientation.Horizontal, self)
        self._slider.setRange(minimum, maximum)
        self._slider.setSingleStep(step)
        self._slider.setPageStep(step * 2 if step * 2 <= maximum - minimum else step)
        self._slider.setTickPosition(QSlider.TickPosition.TicksBelow)
        self._slider.setTickInterval(tick_every)
        if name:
            self._slider.setAccessibleName(name)
        self._slider.valueChanged.connect(self._on_changed)
        row.addWidget(self._slider, 1)
        self._label = QLabel(self)
        self._label.setMinimumWidth(self._label.fontMetrics().horizontalAdvance(f"{maximum}{suffix}") + 6)
        row.addWidget(self._label)
        self._on_changed(self._slider.value())

    def _on_changed(self, value: int) -> None:
        self._label.setText(f"{value}{self._suffix}")
        self._slider.setAccessibleDescription(f"{value}{self._suffix}")
        self.value_changed.emit(value)

    def value(self) -> int:
        return self._slider.value()

    def set_value(self, value: int) -> None:
        self._slider.setValue(value)

    def slider(self) -> QSlider:
        return self._slider

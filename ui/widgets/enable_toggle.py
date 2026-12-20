"""An Enable / Disable button, with a note beside it (such as "Used in Area 2"). While it is off it is a green
Enable; while it is on it is a red Disable, so the button always says what pressing it does. It only shows and
asks: whoever owns it decides what enabling or disabling it does, then calls show_state()."""
from PySide6.QtCore import Signal
from PySide6.QtWidgets import QHBoxLayout, QLabel, QPushButton, QWidget

from ui.constants import DANGER_BUTTON_STYLE, START_BUTTON_STYLE, WARNING_COLOR


class EnableToggle(QWidget):
    # The button was pressed to enable it, or to disable it.
    enable_requested = Signal()
    disable_requested = Signal()

    def __init__(self, name: str, parent: QWidget) -> None:
        """name: what is being enabled, for the screen reader ("Windows OCR")."""
        super().__init__(parent)
        self._name = name
        row = QHBoxLayout(self)
        row.setContentsMargins(0, 0, 0, 0)
        self._button = QPushButton(self)
        self._button.setCheckable(True)
        self._button.setMinimumWidth(130)
        self._button.toggled.connect(self._on_toggled)
        row.addWidget(self._button)
        self._note = QLabel(self)
        self._note.setStyleSheet(f"color: {WARNING_COLOR}; font-weight: bold; margin-left: 12px;")
        row.addWidget(self._note)
        row.addStretch()
        self._showing = False
        self.show_state(False)

    def _on_toggled(self, checked: bool) -> None:
        if self._showing:
            return
        (self.enable_requested if checked else self.disable_requested).emit()

    def show_state(self, enabled: bool, note: str = "") -> None:
        """Whether the button is down, and the (yellow) note beside it."""
        self._showing = True
        self._button.setChecked(enabled)
        self._button.setText("Disable" if enabled else "Enable")
        self._button.setAccessibleName(f"{self._name}: {'enabled' if enabled else 'not enabled'}")
        self._button.setStyleSheet(DANGER_BUTTON_STYLE if enabled else START_BUTTON_STYLE)
        self._showing = False
        self._note.setText(note)
        self._note.setVisible(bool(note))

    def focus_button(self) -> QPushButton:
        """The button to give the focus to when its panel opens."""
        return self._button

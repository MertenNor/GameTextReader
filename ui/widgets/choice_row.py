"""A few choices side by side, one picked at a time (the Submit window and the Reviewer use it for what a layout is for)."""
from PySide6.QtCore import Signal
from PySide6.QtWidgets import QButtonGroup, QHBoxLayout, QPushButton, QWidget


class ChoiceRow(QWidget):
    """A few choices side by side, one picked at a time: the picked one is highlighted. None is picked to begin with."""

    changed = Signal()

    def __init__(self, choices: list[str], name: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setAccessibleName(name)
        row = QHBoxLayout(self)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(4)
        self._group = QButtonGroup(self)
        self._group.setExclusive(True)
        self._buttons: list[QPushButton] = []
        for choice in choices:
            button = QPushButton(choice, self)
            button.setCheckable(True)
            button.setMinimumWidth(0)
            button.setStyleSheet(
                "QPushButton { padding: 4px 14px; }"
                "QPushButton:checked { background-color: #1a6fd1; color: #ffffff; border: 1px solid #1257a8; font-weight: bold; }"
            )
            button.setAccessibleName(choice)
            button.setAccessibleDescription(f"{name}: {choice}")
            self._group.addButton(button)
            self._buttons.append(button)
            row.addWidget(button)
        row.addStretch()
        self._group.buttonToggled.connect(lambda _button, checked: self.changed.emit() if checked else None)
        self.setFocusProxy(self._buttons[0])

    def currentData(self) -> str:
        """The one picked, or "" when none is."""
        return next((button.text() for button in self._buttons if button.isChecked()), "")

    def set_current(self, value: str) -> None:
        """Picks the choice with these words (none is picked when no choice has them)."""
        for button in self._buttons:
            button.setChecked(button.text() == value)

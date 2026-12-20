"""Asked once, after the first start on a computer that has Tesseract: which OCR engine reads the screen, Windows OCR or
Tesseract. It only asks: the caller does what was chosen."""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QButtonGroup, QDialog, QDialogButtonBox, QFrame, QHBoxLayout, QLabel, QRadioButton, QVBoxLayout, QWidget

_BOX_STYLE = (
    "QFrame#engineChoice { background-color: #ffffff; border: 1px solid #b9c7d6; border-radius: 8px; }"
    'QFrame#engineChoice[picked="true"] { border: 2px solid #1a5fb4; background-color: #eef4fb; }'
)


class _Choice(QFrame):
    """One engine: its name (a radio button, so the keyboard and a screen reader can pick it) and what it is. Pressing
    anywhere on the box picks it."""

    def __init__(self, name: str, words: str, parent: QWidget) -> None:
        super().__init__(parent)
        self.setObjectName("engineChoice")
        self.setStyleSheet(_BOX_STYLE)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFixedWidth(230)
        column = QVBoxLayout(self)
        column.setContentsMargins(12, 10, 12, 12)
        column.setSpacing(8)
        self.radio = QRadioButton(name, self)
        font = self.radio.font()
        font.setBold(True)
        self.radio.setFont(font)  # (A style sheet would hide the circle.)
        self.radio.setAccessibleDescription(words)
        self.radio.toggled.connect(self._show_picked)
        column.addWidget(self.radio)
        label = QLabel(words, self)
        label.setWordWrap(True)
        label.setStyleSheet("background: transparent;")
        column.addWidget(label)
        column.addStretch()

    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self.radio.setChecked(True)
            self.radio.setFocus()

    def _show_picked(self, picked: bool) -> None:
        self.setProperty("picked", picked)
        self.style().unpolish(self)
        self.style().polish(self)


class FirstOcrChoiceDialog(QDialog):
    """After Accepted, `tesseract` says which one was picked. Windows OCR is picked at first."""

    def __init__(self, parent: QWidget | None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Choose an OCR Engine")
        column = QVBoxLayout(self)
        column.setContentsMargins(20, 18, 20, 16)
        column.setSpacing(12)
        heading = QLabel("Choose how GameTextReader reads text", self)
        heading.setStyleSheet("font-weight: bold; font-size: 15px;")
        column.addWidget(heading)
        intro = "Text on your screen is read by an OCR engine. Pick one to start with.\nYou can change it any time in Add-ons."
        column.addWidget(QLabel(intro, self))
        self.setAccessibleDescription(intro)

        row = QHBoxLayout()
        row.setSpacing(12)
        windows = _Choice("Windows OCR", "New GameTextReader default.\nBuilt into Windows.", self)
        tesseract = _Choice("Tesseract", "You have this installed.\nGameTextReader legacy default.", self)
        self._tesseract = tesseract.radio
        group = QButtonGroup(self)
        for choice in (windows, tesseract):
            group.addButton(choice.radio)
            row.addWidget(choice)
        column.addLayout(row)

        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, self)
        buttons.button(QDialogButtonBox.StandardButton.Ok).setText("Select")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        column.addWidget(buttons)
        windows.radio.setChecked(True)
        windows.radio.setFocus()

    @property
    def tesseract(self) -> bool:
        return self._tesseract.isChecked()

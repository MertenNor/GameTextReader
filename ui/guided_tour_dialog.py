"""The question after the welcome window: a big blue button to be shown around, and a plain one to do it later. The window only asks;
`take_tour` says which button was pressed."""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QDialog, QHBoxLayout, QLabel, QPushButton, QVBoxLayout, QWidget

from constants import APP_TITLE
from ui.constants import ADD_BUTTON_STYLE

# The same blue as the other main buttons, a little bigger.
TOUR_BUTTON_STYLE = ADD_BUTTON_STYLE + "QPushButton { font-size: 14px; padding: 8px 22px; border-radius: 5px; }"
BUTTON_WIDTH, BUTTON_HEIGHT = 170, 40


class GuidedTourDialog(QDialog):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Guided Tour")
        self.take_tour = False
        layout = QVBoxLayout(self)
        layout.setContentsMargins(24, 20, 24, 20)
        layout.setSpacing(16)
        question = QLabel(f"Want to be shown how {APP_TITLE} works?", self)
        question.setStyleSheet("font-size: 16px; font-weight: bold;")
        question.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        question.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        layout.addWidget(question)

        row = QHBoxLayout()
        row.setSpacing(12)
        row.addStretch()
        tour = QPushButton("Guided Tour", self)
        tour.setAccessibleName("Guided Tour")
        tour.setStyleSheet(TOUR_BUTTON_STYLE)
        tour.setAccessibleDescription("Closes this window and shows where to click, one step at a time")
        tour.setDefault(True)
        tour.clicked.connect(self._on_tour)
        later = QPushButton("I'll do the guide later", self)
        later.setAccessibleDescription("Closes this window. The guides are in Help & Info, under Step-by-Step Guides")
        later.clicked.connect(self.reject)
        for button in (tour, later):
            button.setFixedSize(BUTTON_WIDTH, BUTTON_HEIGHT)
            row.addWidget(button)
        row.addStretch()
        layout.addLayout(row)
        tour.setFocus()

    def _on_tour(self) -> None:
        self.take_tour = True
        self.accept()

"""The question when a hotkey that is being set is already used by something else: which hotkey, who has it, and
what each of the three answers does."""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QDialog, QGridLayout, QLabel, QPushButton, QVBoxLayout, QWidget

from ui.constants import SECONDARY_TEXT_STYLE
from ui.hotkeys.hotkey_button import HotkeyButton

USE, KEEP, ANOTHER = "use", "keep", "another"


class HotkeyConflictDialog(QDialog):
    def __init__(self, hotkey: str, owner: str, new_owner: str, parent: QWidget | None = None) -> None:
        """hotkey: the one being set. owner: what has it now. new_owner: what it is being set for."""
        super().__init__(parent)
        self.setWindowTitle("Hotkey Already Used")
        self.choice = KEEP
        layout = QVBoxLayout(self)

        # The hotkey drawn like it is everywhere else, then who has it.
        top = QGridLayout()
        key = HotkeyButton(hotkey, self)
        key.set_hotkey(hotkey, hotkey)
        key.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        key.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
        top.addWidget(key, 0, 0, Qt.AlignmentFlag.AlignLeft)
        used = QLabel(f"is already used by <b>{owner}</b>.", self)
        top.addWidget(used, 0, 1)
        top.setColumnStretch(2, 1)
        layout.addLayout(top)
        setting = QLabel(f"You are setting the hotkey for <b>{new_owner}</b>.", self)
        setting.setStyleSheet(SECONDARY_TEXT_STYLE)
        layout.addWidget(setting)

        # What each answer does.
        answers = QGridLayout()
        answers.setHorizontalSpacing(12)
        for row, (choice, button_text, what) in enumerate(
            (
                (USE, f"Use It for {new_owner}", f"{owner} will have no hotkey."),
                (KEEP, f"Keep It for {owner}", "Nothing changes."),
                (ANOTHER, "Choose Another Hotkey", "Press a different key."),
            )
        ):
            button = QPushButton(button_text, self)
            button.clicked.connect(lambda _checked=False, choice=choice: self._answer(choice))
            if choice == KEEP:
                button.setDefault(True)
            answers.addWidget(button, row, 0)
            note = QLabel(what, self)
            note.setStyleSheet(SECONDARY_TEXT_STYLE)
            answers.addWidget(note, row, 1)
        answers.setColumnStretch(1, 1)
        layout.addLayout(answers)

    def _answer(self, choice: str) -> None:
        self.choice = choice
        self.accept()

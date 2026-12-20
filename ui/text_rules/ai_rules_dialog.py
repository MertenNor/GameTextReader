"""The "Add Rule With Help From AI" window: copy a ready-made prompt into any AI
chat, describe there what should change, then paste the AI's answer back
here to add the rules it wrote."""
from PySide6.QtCore import Qt, QTimer
from PySide6.QtWidgets import (
    QApplication,
    QDialog,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from services.automation.text_replacement_service import (
    AI_PROMPT,
    CHANGE_NUMBER,
    ReplacementRule,
    RuleProblem,
    ai_fix_message,
    parse_ai_rules,
)

# How long "Copied." stays next to the copy button.
COPIED_SHOWN_MS = 1500


class AiRulesDialog(QDialog):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Add Rule With Help From AI")
        self.resize(600, 320)
        self._rules: list[ReplacementRule] = []
        self._problems: list[RuleProblem] = []

        layout = QVBoxLayout(self)

        step_one = QLabel(
            "<b>1.</b> Send the text below to an AI chat, like ChatGPT. It will guide you on what to do next.",
            self,
        )
        step_one.setWordWrap(True)
        layout.addWidget(step_one)

        self._prompt_view = QPlainTextEdit(AI_PROMPT, self)
        self._prompt_view.setReadOnly(True)
        self._prompt_view.setAccessibleName("Text to copy into the AI chat")
        layout.addWidget(self._prompt_view, 1)

        copy_row = QHBoxLayout()
        self._copy_button = QPushButton("Copy Text Prompt", self)
        self._copy_button.setAccessibleDescription("Copy the text prompt above to the clipboard")
        self._copy_button.clicked.connect(self._on_copy)
        copy_row.addWidget(self._copy_button)
        self._copied_label = QLabel(self)
        copy_row.addWidget(self._copied_label)
        copy_row.addStretch()
        layout.addLayout(copy_row)

        step_two = QLabel("<b>2.</b> Paste the code block the AI gives you here:", self)
        layout.addWidget(step_two)

        self._answer_edit = QPlainTextEdit(self)
        self._answer_edit.setAccessibleName("The AI's answer")
        self._answer_edit.setPlaceholderText("Paste the code that the AI answers with in this window.")
        self._answer_edit.textChanged.connect(self._on_answer_changed)
        layout.addWidget(self._answer_edit, 1)

        self._found_label = QLabel(self)
        self._found_label.setWordWrap(True)
        # Focusable so a screen reader can reach the list of found rules.
        self._found_label.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        layout.addWidget(self._found_label)

        buttons = QHBoxLayout()
        buttons.addStretch()
        self._add_button = QPushButton("Add These Rules", self)
        self._add_button.setEnabled(False)
        self._add_button.clicked.connect(self._on_add_clicked)
        buttons.addWidget(self._add_button)
        cancel_button = QPushButton("Cancel", self)
        cancel_button.clicked.connect(self.reject)
        buttons.addWidget(cancel_button)
        layout.addLayout(buttons)

        self._copy_button.setFocus()

    def rules(self) -> list[ReplacementRule]:
        """The rules found in the pasted answer."""
        return self._rules

    def _on_copy(self) -> None:
        QApplication.clipboard().setText(AI_PROMPT)
        self._copied_label.setText("Copied.")
        QTimer.singleShot(COPIED_SHOWN_MS, lambda: self._copied_label.setText(""))

    def _on_answer_changed(self) -> None:
        answer = self._answer_edit.toPlainText()
        if not answer.strip():
            self._rules, self._problems = [], []
            self._found_label.setText("")
            self._add_button.setEnabled(False)
            return

        self._rules, self._problems = parse_ai_rules(answer)
        lines = []
        if self._rules:
            count = len(self._rules)
            lines.append(f"Found {count} rule{'s' if count != 1 else ''}:")
            lines.extend(f"  {_describe(rule)}" for rule in self._rules)
        if self._problems:
            lines.append("Can't be used:")
            lines.extend(f"  {problem.plain}" for problem in self._problems)
        self._found_label.setText("\n".join(lines))
        # Read out in full when a screen reader moves to it.
        self._found_label.setAccessibleName(" ".join(lines))
        # Clickable whenever something was pasted, so problems always get
        # explained in the pop-up instead of the button just staying grey.
        self._add_button.setEnabled(True)

    def _on_add_clicked(self) -> None:
        if not self._problems:
            self.accept()
            return

        total = len(self._rules) + len(self._problems)
        problem_lines = "\n".join(f"  • {problem.plain}" for problem in self._problems)
        if self._rules:
            heading = f"{len(self._problems)} of {total} rules can't be used:"
        else:
            heading = "None of the rules can be used:"
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Icon.Warning)
        box.setWindowTitle("Some Rules Have Errors")
        box.setText(
            f"{heading}\n{problem_lines}\n\n"
            'Press "Copy Message for the AI", paste it into the AI chat and press Send. '
            "The AI will then fix the rules and give you new code to paste."
        )
        copy_button = box.addButton("Copy Message for the AI", QMessageBox.ButtonRole.ActionRole)
        add_button = None
        if self._rules:
            count = len(self._rules)
            add_button = box.addButton(
                f"Add the {count} Working Rule{'s' if count != 1 else ''}", QMessageBox.ButtonRole.AcceptRole
            )
        box.addButton(QMessageBox.StandardButton.Cancel)
        box.setDefaultButton(copy_button)
        box.exec()

        clicked = box.clickedButton()
        if clicked is copy_button:
            QApplication.clipboard().setText(ai_fix_message(self._problems))
            self._found_label.setText(self._found_label.text() + "\n\nMessage for the AI copied.")
        elif add_button is not None and clicked is add_button:
            self.accept()


def _describe(rule: ReplacementRule) -> str:
    """One rule in plain words, for the list of rules found in the answer."""
    if rule.change == CHANGE_NUMBER:
        return f'The number after "{rule.find}": says "{rule.higher_text}" or "{rule.lower_text}" (changes)'
    if rule.change:
        watched = f'The text after "{rule.find}"' if rule.find.strip() else "The whole scan"
        return f'{watched}: says "{rule.changed_text}" when it changed (changes)'
    kind = " (pattern)" if rule.regex else ""
    said = f'"{rule.replace}"' if rule.replace else "nothing (removed)"
    return f'"{rule.find}"{kind} will be read as {said}'

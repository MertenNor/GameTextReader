"""The Regex Rule window: write (or pick a preset for) one regex rule and
try it on a sample line right away - what it matches, what it does on its
own, and what a real scan would say once every other rule runs too - with
a plain-English guide for anyone who has never written a pattern."""
import logging
import html
import re

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from services.automation.read_service import speak_text
from services.automation.text_replacement_service import PRESETS, ReplacementRule, apply_rules, rule_error
from services.speech.tts_service import TtsService
from ui.constants import ERROR_COLOR, REPLACED_HIGHLIGHT
from ui.text_rules.text_highlight import highlighted_html

# (symbol, what it means, example) - a starting point, not a full reference.
GUIDE_ROWS = [
    (r"\d+", "one or more digits (a number)", 'matches "45" in "DC: 45"'),
    (r"\s*", "any number of spaces, or none", 'lets "DC:45" and "DC: 45" both match'),
    (r"\w+", "one word (letters, digits or _)", 'matches "Potion" in "Potion x3"'),
    ("(A|B)", "either A or B", "(Failure|Success) matches either word"),
    (".", "any single character", 'D.C matches "DAC", "DBC" and so on'),
    ("*", "zero or more of what's just before it", r'\d* matches "", "5", "50"...'),
    ("+", "one or more of what's just before it", r'\d+ matches "5" or "50", but not ""'),
    ("?", "the thing just before it is optional", 'colou?r matches "color" and "colour"'),
    ("^", "the very start of the line", "^Guard: only matches at the start"),
    (r"\b", "a word edge (whole words only)", r'\bcat\b doesn\'t match "category"'),
    (r"\.", "a real dot (a plain . means any character)", r"3\.5 matches only 3.5"),
    (r"\1  \2", "in Will Be Read As: reuse a (part) of the match", r'(\w+), (\w+) read as \2 \1 swaps two words'),
]

MATCH_HIGHLIGHT = "#cfe8ff"
NO_PRESET_LABEL = "Choose a preset..."


class RegexRuleDialog(QDialog):
    def __init__(
        self,
        rule: ReplacementRule | None,
        other_rules: list[ReplacementRule],
        tts_service: TtsService,
        parent: QWidget | None = None,
    ) -> None:
        """rule: the regex rule to edit, or None for a new one.
        other_rules: every rule, in order, with this one's place marked by
        None (or no None, for a new rule added at the end) - used to show
        what a real scan would say."""
        super().__init__(parent)
        self.setWindowTitle("Edit Regex Rule" if rule is not None else "Add Regex Rule")
        self.resize(680, 360)
        self._other_rules = other_rules
        self._tts_service = tts_service
        start = rule or ReplacementRule(regex=True)

        layout = QVBoxLayout(self)

        preset_row = QHBoxLayout()
        preset_row.addWidget(QLabel("Preset:", self))
        self._preset_combo = QComboBox(self)
        self._preset_combo.setAccessibleName("Preset")
        self._preset_combo.setAccessibleDescription("Fill in a ready-made pattern, with a sample line to try it on")
        self._preset_combo.addItem(NO_PRESET_LABEL)
        for preset in PRESETS:
            self._preset_combo.addItem(preset["name"])
        self._preset_combo.activated.connect(self._on_preset_chosen)
        preset_row.addWidget(self._preset_combo, 1)
        layout.addLayout(preset_row)

        form = QFormLayout()
        self._find_edit = QLineEdit(start.find, self)
        self._find_edit.setAccessibleName("Detected text pattern")
        self._find_edit.setPlaceholderText(r"e.g. (\d+)\s*/\s*(\d+)")
        form.addRow("Detected Text (Pattern):", self._find_edit)
        self._replace_edit = QLineEdit(start.replace, self)
        self._replace_edit.setAccessibleName("Will be read as")
        self._replace_edit.setPlaceholderText(r"e.g. \1 of \2   (leave empty to remove the text)")
        form.addRow("Will Be Read As:", self._replace_edit)
        self._case_checkbox = QCheckBox("Case Sensitive", self)
        self._case_checkbox.setChecked(start.match_case)
        form.addRow("", self._case_checkbox)
        layout.addLayout(form)

        layout.addWidget(self._build_test_box(start.sample))

        # Always shown, filling the rest of the window under the test.
        layout.addWidget(QLabel("Guide:", self))
        self._guide = self._build_guide()
        layout.addWidget(self._guide, 1)

        buttons = QHBoxLayout()
        buttons.addStretch()
        self._save_button = QPushButton("Save Rule", self)
        self._save_button.setDefault(True)
        self._save_button.clicked.connect(self.accept)
        buttons.addWidget(self._save_button)
        cancel_button = QPushButton("Cancel", self)
        cancel_button.clicked.connect(self.reject)
        buttons.addWidget(cancel_button)
        layout.addLayout(buttons)

        for edit in (self._find_edit, self._replace_edit, self._sample_edit):
            edit.textChanged.connect(self._update)
        self._case_checkbox.toggled.connect(self._update)
        self._update()
        (self._find_edit if not start.find else self._sample_edit).setFocus()

    # -- building ---------------------------------------------------------

    def _build_test_box(self, sample: str) -> QGroupBox:
        box = QGroupBox("Example Preview", self)
        form = QFormLayout(box)
        self._sample_edit = QLineEdit(sample, box)
        self._sample_edit.setAccessibleName("Sample text")
        self._sample_edit.setAccessibleDescription(
            "Type a line the way it appears on the screen, including any parts that change, like numbers"
        )
        form.addRow("Sample Text:", self._sample_edit)

        self._matches_label = self._result_label_widget(box)
        form.addRow("Matches:", self._matches_label)
        self._alone_label = self._result_label_widget(box)
        form.addRow("This Rule Alone:", self._alone_label)
        self._all_label = self._result_label_widget(box)
        form.addRow("With All Your Rules:", self._all_label)

        self._read_button = QPushButton("▶ Read Result", box)
        # Without this a screen reader also reads the triangle symbol out.
        self._read_button.setAccessibleName("Read Result")
        self._read_button.setAccessibleDescription("Read the result with all your rules aloud, the way a scan would sound")
        self._read_button.clicked.connect(self._on_read_result)
        read_row = QHBoxLayout()
        read_row.addWidget(self._read_button)
        read_row.addStretch()
        form.addRow("", read_row)
        return box

    @staticmethod
    def _result_label_widget(parent: QWidget) -> QLabel:
        label = QLabel(parent)
        label.setTextFormat(Qt.TextFormat.RichText)
        label.setWordWrap(True)
        # Focusable so a screen reader can reach and read each result.
        label.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        return label

    def _build_guide(self) -> QTableWidget:
        table = QTableWidget(len(GUIDE_ROWS), 3, self)
        table.setHorizontalHeaderLabels(["Symbol", "Means", "Example"])
        table.setAccessibleName("Pattern guide")
        table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        table.verticalHeader().hide()
        table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        table.horizontalHeader().setStretchLastSection(True)
        for row, cells in enumerate(GUIDE_ROWS):
            for column, text in enumerate(cells):
                table.setItem(row, column, QTableWidgetItem(text))
        return table

    # -- behavior ---------------------------------------------------------

    def rule(self) -> ReplacementRule:
        return ReplacementRule(
            find=self._find_edit.text(),
            replace=self._replace_edit.text(),
            match_case=self._case_checkbox.isChecked(),
            regex=True,
            sample=self._sample_edit.text(),
        )

    def _on_preset_chosen(self, index: int) -> None:
        if index == 0:
            return
        preset = PRESETS[index - 1]
        self._find_edit.setText(preset["find"])
        self._replace_edit.setText(preset["replace"])
        self._sample_edit.setText(preset["example"])
        self._sample_edit.setFocus()

    def _all_rules_with_this_one(self, rule: ReplacementRule) -> list[ReplacementRule]:
        if None in self._other_rules:
            return [rule if r is None else r for r in self._other_rules]
        return [*self._other_rules, rule]

    def _update(self) -> None:
        rule = self.rule()
        error = rule_error(rule) if rule.find else "Type a pattern to find."
        self._save_button.setEnabled(error is None)
        sample = rule.sample

        if error is not None:
            self._set_result(self._matches_label, f'<span style="color: {ERROR_COLOR};">{html.escape(error)}</span>', error)
            self._set_result(self._alone_label, "", "")
            self._set_result(self._all_label, "", "")
            return
        if not sample:
            hint = "Type a sample line above."
            self._set_result(self._matches_label, f'<span style="color: #777777;">{hint}</span>', hint)
            self._set_result(self._alone_label, "", "")
            self._set_result(self._all_label, "", "")
            return

        pattern = re.compile(rule.find, 0 if rule.match_case else re.IGNORECASE)
        matches = [m for m in pattern.finditer(sample) if m.end() > m.start()]
        marked = []
        position = 0
        for match in matches:
            marked.append(html.escape(sample[position:match.start()]))
            marked.append(f'<span style="background-color: {MATCH_HIGHLIGHT};">{html.escape(match.group())}</span>')
            position = match.end()
        marked.append(html.escape(sample[position:]))
        count = len(matches)
        summary = f"{count} match{'es' if count != 1 else ''}" if count else "No match"
        self._set_result(
            self._matches_label,
            f"<b>{summary}:</b> {''.join(marked)}" if count else f"<b>{summary}</b>",
            f"{summary}: " + ", ".join(m.group() for m in matches) if count else summary,
        )

        alone = apply_rules(sample, [rule])
        self._set_result(self._alone_label, highlighted_html(alone, REPLACED_HIGHLIGHT), alone.text)

        together = apply_rules(sample, self._all_rules_with_this_one(rule))
        self._set_result(self._all_label, highlighted_html(together, REPLACED_HIGHLIGHT), together.text)

    @staticmethod
    def _set_result(label: QLabel, rich_text: str, spoken: str) -> None:
        label.setText(rich_text)
        label.setAccessibleName(spoken or "empty")

    def _on_read_result(self) -> None:
        rule = self.rule()
        if not rule.sample or rule_error(rule) is not None:
            return
        try:
            speak_text(self._tts_service, apply_rules(rule.sample, self._all_rules_with_this_one(rule)).text)
        except Exception as error:
            logging.error("Rule test: reading the sample aloud failed: %s", error)


def other_rules_marking(rules: list[ReplacementRule], index: int | None) -> list[ReplacementRule | None]:
    """rules with the one being edited (at index) swapped for None, the
    shape RegexRuleDialog's other_rules expects."""
    return [None if i == index else r for i, r in enumerate(rules)] if index is not None else list(rules)

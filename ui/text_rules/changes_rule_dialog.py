"""The Changes Rule window: a rule that compares each scan with the area's
last one - a number going up or down, or the text changing - and says so,
in the user's own words. Includes a test with a made-up last and current
scan."""
from dataclasses import replace

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QRadioButton,
    QVBoxLayout,
    QWidget,
)

from services.automation.text_replacement_service import (
    FILL_AMOUNT,
    FILL_LAST,
    FILL_NOW,
    CHANGE_NUMBER,
    CHANGE_TEXT,
    SAY_AFTER,
    SAY_BEFORE,
    SAY_INSTEAD,
    ReplacedText,
    ReplacementRule,
    apply_change_rule,
    rule_error,
)
from ui.constants import REPLACED_HIGHLIGHT
from ui.text_rules.text_highlight import highlighted_html


# A box that must be filled in before the rule can be saved.
# Orange rather than red: a reminder of what's still needed, not an error.
MISSING_COLOR = "#f39c12"
MISSING_FIELD_STYLE = f"QLineEdit {{ border: 2px solid {MISSING_COLOR}; }}"
# Filled into "The text after:" for a new rule, a common example.
DEFAULT_TEXT_AFTER = "Objective:"

# The "Ready-made wording" choices: (what it sounds like with a last scan of 3
# and 5 now, when higher wording, when lower wording).
READY_MADE_WORDING = [
    ("2 higher than last scan", "[amount] higher than last scan", "[amount] lower than last scan"),
    ("Higher than 3, now 5", "higher than [last], now [now]", "lower than [last], now [now]"),
    ("Was 3, now 5", "was [last], now [now]", "was [last], now [now]"),
    ("Up 2, now 5", "up [amount], now [now]", "down [amount], now [now]"),
]


class ChangesRuleDialog(QDialog):
    def __init__(self, rule: ReplacementRule | None, parent: QWidget | None = None) -> None:
        """rule: the Changes rule to edit, or None for a new one."""
        super().__init__(parent)
        self.setWindowTitle("Edit Changes Rule" if rule is not None else "Add Changes Rule")
        self.resize(560, 415)
        self._start = rule or ReplacementRule(change=CHANGE_NUMBER)

        layout = QVBoxLayout(self)

        kind_row = QHBoxLayout()
        kind_row.addWidget(QLabel("What changes?", self))
        self._number_radio = QRadioButton("A number", self)
        self._number_radio.setAccessibleDescription("Say whether a number went up or down since the last scan")
        self._text_radio = QRadioButton("The text", self)
        self._text_radio.setAccessibleDescription("Say whether the scanned text is different from the last scan")
        kinds = QButtonGroup(self)
        kinds.addButton(self._number_radio)
        kinds.addButton(self._text_radio)
        (self._text_radio if self._start.change == CHANGE_TEXT else self._number_radio).setChecked(True)
        kind_row.addWidget(self._number_radio)
        kind_row.addWidget(self._text_radio)
        kind_row.addStretch()
        layout.addLayout(kind_row)

        # -- a number --
        self._number_box = QGroupBox("Number", self)
        number_form = QFormLayout(self._number_box)
        is_number_rule = self._start.change != CHANGE_TEXT
        self._find_edit = QLineEdit(self._start.find if is_number_rule else "", self._number_box)
        self._find_edit.setAccessibleName("Watch the number after")
        self._find_edit.setPlaceholderText("e.g. Stars:")
        number_form.addRow("Watch the number after:", self._find_edit)
        self._wording_combo = QComboBox(self._number_box)
        self._wording_combo.setAccessibleName("Ready-made wording")
        self._wording_combo.setAccessibleDescription("Fills in both the higher and the lower wording below")
        self._wording_combo.addItem("Choose a ready-made wording...")
        for example, _higher, _lower in READY_MADE_WORDING:
            self._wording_combo.addItem(example)
        self._wording_combo.activated.connect(self._on_wording_chosen)
        number_form.addRow("Ready-made wording:", self._wording_combo)
        self._higher_edit = QLineEdit(self._start.higher_text, self._number_box)
        self._higher_edit.setAccessibleName("When it's higher, say")
        number_form.addRow("When it's higher, say:", self._higher_edit)
        self._lower_edit = QLineEdit(self._start.lower_text, self._number_box)
        self._lower_edit.setAccessibleName("When it's lower, say")
        number_form.addRow("When it's lower, say:", self._lower_edit)
        self._say_amount_checkbox = QCheckBox("Say how much it changed", self._number_box)
        self._say_amount_checkbox.setAccessibleDescription(
            f'Puts the amount where {FILL_AMOUNT} is, like "2 higher". Off, it just says "higher".'
        )
        self._say_amount_checkbox.setChecked(self._start.say_amount)
        number_form.addRow("", self._say_amount_checkbox)
        self._number_position_combo = self._position_combo(
            self._number_box, "the number", self._start.say_position if is_number_rule else "", SAY_AFTER
        )
        number_form.addRow("Say it:", self._number_position_combo)
        amount_note = QLabel(
            f"{FILL_AMOUNT} = how much it changed, {FILL_LAST} = the number last scan, "
            f"{FILL_NOW} = the number now. Use them anywhere in your wording.",
            self._number_box,
        )
        amount_note.setWordWrap(True)
        amount_note.setStyleSheet("color: #666666;")
        number_form.addRow("", amount_note)
        layout.addWidget(self._number_box)

        # -- the text --
        self._text_box = QGroupBox("Text", self)
        text_form = QFormLayout(self._text_box)
        self._whole_scan_radio = QRadioButton("The whole scan", self._text_box)
        after_widget = QWidget(self._text_box)
        after_row = QHBoxLayout(after_widget)
        after_row.setContentsMargins(0, 0, 0, 0)
        self._text_after_radio = QRadioButton("The text after:", after_widget)
        self._text_after_radio.setAccessibleDescription(
            "Only the rest of that line counts, so other changing text in the area is ignored"
        )
        text_after = self._start.find if not is_number_rule else ""
        self._text_after_edit = QLineEdit(text_after or DEFAULT_TEXT_AFTER, after_widget)
        self._text_after_edit.setAccessibleName("Watch the text after")
        self._text_after_edit.setMinimumWidth(200)
        after_row.addWidget(self._text_after_radio)
        after_row.addWidget(self._text_after_edit, 1)
        watched = QButtonGroup(self)
        watched.addButton(self._whole_scan_radio)
        watched.addButton(self._text_after_radio)
        watching_after = not is_number_rule and bool(self._start.find.strip())
        (self._text_after_radio if watching_after else self._whole_scan_radio).setChecked(True)
        text_form.addRow("Watch:", self._whole_scan_radio)
        text_form.addRow("", after_widget)
        self._changed_edit = QLineEdit(self._start.changed_text, self._text_box)
        self._changed_edit.setAccessibleName("When it changed, say")
        text_form.addRow("When it changed, say:", self._changed_edit)
        self._text_position_combo = self._position_combo(
            self._text_box, "the text", self._start.say_position if not is_number_rule else "", SAY_BEFORE
        )
        text_form.addRow("Say it:", self._text_position_combo)
        layout.addWidget(self._text_box)

        same_row = QHBoxLayout()
        self._say_same_checkbox = QCheckBox("When nothing changed, say:", self)
        self._say_same_checkbox.setChecked(self._start.say_same)
        same_row.addWidget(self._say_same_checkbox)
        self._same_edit = QLineEdit(self._start.same_text, self)
        self._same_edit.setAccessibleName("When nothing changed, say")
        same_row.addWidget(self._same_edit, 1)
        layout.addLayout(same_row)

        compare_box = QGroupBox("Compare with", self)
        compare_layout = QVBoxLayout(compare_box)
        self._own_area_radio = QRadioButton("Each area only compares with its own last scan", compare_box)
        self._any_area_radio = QRadioButton("Compare with the last scan from any area", compare_box)
        areas = QButtonGroup(self)
        areas.addButton(self._own_area_radio)
        areas.addButton(self._any_area_radio)
        (self._any_area_radio if self._start.any_area else self._own_area_radio).setChecked(True)
        compare_layout.addWidget(self._any_area_radio)
        compare_layout.addWidget(self._own_area_radio)
        layout.addWidget(compare_box)

        layout.addWidget(self._build_test_box())
        layout.addStretch()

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

        for edit in (
            self._find_edit,
            self._higher_edit,
            self._lower_edit,
            self._changed_edit,
            self._same_edit,
            self._last_edit,
            self._this_edit,
        ):
            edit.textChanged.connect(self._update)
        self._say_same_checkbox.toggled.connect(self._update)
        self._number_radio.toggled.connect(self._on_kind_changed)
        # Keeps the example test lines using the word being typed.
        self._find_edit.textChanged.connect(self._on_kind_changed)
        self._text_after_edit.textChanged.connect(self._on_kind_changed)
        self._text_after_radio.toggled.connect(self._on_kind_changed)
        self._say_amount_checkbox.toggled.connect(self._update)
        self._number_position_combo.currentIndexChanged.connect(self._update)
        self._text_position_combo.currentIndexChanged.connect(self._update)
        self._on_kind_changed()

    @staticmethod
    def _position_combo(parent: QWidget, what: str, current: str, default: str) -> QComboBox:
        """A "Say it:" dropdown: before, after or instead of `what`."""
        combo = QComboBox(parent)
        combo.setAccessibleName("Say it")
        for position, label in ((SAY_BEFORE, "Before"), (SAY_AFTER, "After"), (SAY_INSTEAD, "Instead of")):
            combo.addItem(f"{label} {what}", position)
        combo.setCurrentIndex(max(0, combo.findData(current or default)))
        return combo

    def _build_test_box(self) -> QGroupBox:
        box = QGroupBox("Example Preview", self)
        form = QFormLayout(box)
        self._last_edit = QLineEdit(box)
        self._last_edit.setAccessibleName("Last scan")
        form.addRow("Last Scan:", self._last_edit)
        self._this_edit = QLineEdit(box)
        self._this_edit.setAccessibleName("This scan")
        form.addRow("This Scan:", self._this_edit)
        self._result_label = QLabel(box)
        self._result_label.setTextFormat(Qt.TextFormat.RichText)
        self._result_label.setWordWrap(True)
        # Focusable so a screen reader can reach and read the result.
        self._result_label.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        form.addRow("Read As:", self._result_label)
        return box

    def rule(self) -> ReplacementRule:
        is_number = self._number_radio.isChecked()
        if is_number:
            find = self._find_edit.text()
        else:
            find = self._text_after_edit.text() if self._text_after_radio.isChecked() else ""
        return replace(
            self._start,
            find=find,
            say_amount=self._say_amount_checkbox.isChecked(),
            say_position=(self._number_position_combo if is_number else self._text_position_combo).currentData(),
            replace="",
            regex=False,
            change=CHANGE_NUMBER if is_number else CHANGE_TEXT,
            higher_text=self._higher_edit.text(),
            lower_text=self._lower_edit.text(),
            changed_text=self._changed_edit.text(),
            same_text=self._same_edit.text(),
            say_same=self._say_same_checkbox.isChecked(),
            any_area=self._any_area_radio.isChecked(),
        )

    def _on_wording_chosen(self, index: int) -> None:
        if index == 0:
            return
        _example, higher, lower = READY_MADE_WORDING[index - 1]
        self._higher_edit.setText(higher)
        self._lower_edit.setText(lower)
        self._say_amount_checkbox.setChecked(True)

    def _on_kind_changed(self) -> None:
        is_number = self._number_radio.isChecked()
        self._number_box.setVisible(is_number)
        self._text_box.setVisible(not is_number)
        # Example test lines for whichever kind is picked, unless the user
        # already typed their own.
        if is_number:
            word = self._find_edit.text().strip() or "Stars:"
            examples = (f"{word} 3", f"{word} 5")
        elif self._text_after_radio.isChecked():
            word = self._text_after_edit.text().strip() or "Objective:"
            examples = (f"{word} Find the key", f"{word} Open the door")
        else:
            examples = ("Find the key", "Open the door")
        for edit, example in ((self._last_edit, examples[0]), (self._this_edit, examples[1])):
            if not edit.text() or edit.property("example"):
                edit.blockSignals(True)
                edit.setText(example)
                edit.blockSignals(False)
                edit.setProperty("example", True)
        self._update()

    def _update(self) -> None:
        # Once the user edits a test line it's theirs, not an example.
        for edit in (self._last_edit, self._this_edit):
            if edit.hasFocus():
                edit.setProperty("example", False)

        self._same_edit.setEnabled(self._say_same_checkbox.isChecked())
        self._text_after_edit.setEnabled(self._text_after_radio.isChecked())
        rule = self.rule()
        error = rule_error(rule)
        word_missing = self._text_radio.isChecked() and self._text_after_radio.isChecked() and not rule.find.strip()
        if error is None and word_missing:
            error = "Type the word in front of the text to watch."
        self._text_after_edit.setStyleSheet(MISSING_FIELD_STYLE if word_missing else "")
        number_missing = self._number_radio.isChecked() and not self._find_edit.text().strip()
        self._find_edit.setStyleSheet(MISSING_FIELD_STYLE if number_missing else "")
        self._save_button.setEnabled(error is None)
        if error is not None:
            self._result_label.setText(f'<span style="color: {MISSING_COLOR}; font-weight: bold;">{error}</span>')
            self._result_label.setAccessibleName(error)
            return

        # The two test lines, read one after the other like two real scans.
        memory: dict = {}
        apply_change_rule(ReplacedText(self._last_edit.text()), rule, memory, "test")
        result = apply_change_rule(ReplacedText(self._this_edit.text()), rule, memory, "test")
        self._result_label.setText(highlighted_html(result, REPLACED_HIGHLIGHT))
        self._result_label.setAccessibleName(f"Read as: {result.text}")

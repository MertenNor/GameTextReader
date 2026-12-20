"""The Text Filters page: this layout's filters, which clean up recognized
text before Text Replacement and speech. The page only edits the settings
in TextFilters; the filtering itself happens in text_filter_service."""
from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QHBoxLayout,
    QLabel,
    QPlainTextEdit,
    QRadioButton,
    QVBoxLayout,
    QWidget,
)

from services.automation.text_filter_service import (
    LETTERS,
    LETTERS_AND_LONE_NUMBERS,
    LETTERS_AND_NUMBERS,
    TextFilters,
)
from ui.constants import SECONDARY_TEXT_STYLE
from ui.widgets.separators import build_section_header, build_vertical_separator

# How far an option's explanation (and Letters Only's choices) sit in from
# its checkbox, so they line up with the checkbox's text.
EXPLANATION_INDENT = 22
IGNORED_WORDS_HEIGHT = 64
# Extra space above a section that follows another in the same column.
SECTION_GAP = 12

LETTERS_CHOICES = [
    (LETTERS, "No Numbers"),
    (LETTERS_AND_NUMBERS, "Also Read Numbers"),
    (LETTERS_AND_LONE_NUMBERS, "Standalone Numbers Only"),
]


class TextFiltersPage(QWidget):
    def __init__(self, text_filters: TextFilters, parent: QWidget | None = None) -> None:
        super().__init__(parent)

        self.text_filters = text_filters
        self._applying = False

        # No scroll area of its own: the Text Rules page scrolls as a whole.
        content = self
        columns = QHBoxLayout(content)
        columns.setContentsMargins(20, 8, 20, 4)
        columns.setSpacing(32)
        # Built left column first, so Tab and screen readers go down the
        # left column before the right one.
        left = self._column(columns)
        columns.addWidget(build_vertical_separator(content))
        right = self._column(columns)

        # -- left: Ignored Words
        left.addWidget(build_section_header("Ignored Words", content))
        explanation = (
            "Enter words or phrases to ignore (comma-separated). "
            "These will be filtered out from the text before reading."
        )
        words_label = QLabel(explanation, content)
        words_label.setWordWrap(True)
        words_label.setStyleSheet(SECONDARY_TEXT_STYLE)
        left.addWidget(words_label)
        self._ignored_words_edit = QPlainTextEdit(content)
        self._ignored_words_edit.setPlaceholderText("Example: word1, word2, phrase with spaces, hi")
        self._ignored_words_edit.setAccessibleName("Ignored Words")
        self._ignored_words_edit.setAccessibleDescription(explanation)
        # Tab moves on to the next option instead of typing a tab character.
        self._ignored_words_edit.setTabChangesFocus(True)
        self._ignored_words_edit.setFixedHeight(IGNORED_WORDS_HEIGHT)
        self._ignored_words_edit.textChanged.connect(self._on_changed)
        left.addWidget(self._ignored_words_edit)
        self.first_focus_widget = self._ignored_words_edit

        # -- left: Chat and Repeated Text
        left.addSpacing(SECTION_GAP)
        left.addWidget(build_section_header("Chat and Repeated Text", content))
        self._ignore_usernames = self._add_option(
            left, content, "Ignore Usernames",
            'Skips a name at the start of a line, like "Player123:" in chat.',
            experimental=True,
        )
        self._ignore_already_read = self._add_option(
            left, content, "Ignore Previously Spoken Text",
            "Each area only reads lines it hasn't read before.",
        )

        # -- right: Fix OCR Mistakes
        right.addWidget(build_section_header("Fix OCR Mistakes", content))
        self._char_normalization = self._add_option(
            right, content, "Character Normalization (default on)",
            '"|" is read as "I", and "H3LLO" as "HELLO". Real numbers are left alone.',
        )
        self._ignore_gibberish = self._add_option(
            right, content, "Ignore Gibberish",
            'Skips OCR garbage, like "~-;", "Il1|" or "xxxx", and lines that are mostly garbage.',
            experimental=True,
        )
        self._letters_only = self._add_option(
            right, content, "Read only letters or numbers",
            "Removes symbols and punctuation, so only letters or numbers are read.",
        )
        choices = QVBoxLayout()
        choices.setContentsMargins(EXPLANATION_INDENT * 2, 0, 0, 0)
        choices.setSpacing(2)
        self._letters_group = QButtonGroup(self)
        self._letters_buttons: dict[str, QRadioButton] = {}
        for value, label in LETTERS_CHOICES:
            button = QRadioButton(label, content)
            self._letters_group.addButton(button)
            self._letters_buttons[value] = button
            button.toggled.connect(self._on_changed)
            choices.addWidget(button)
        self._letters_buttons[LETTERS_AND_LONE_NUMBERS].setAccessibleDescription(
            'Reads numbers that stand on their own, like "50", but not ones stuck to letters, like "HP10"'
        )
        right.addLayout(choices)
        self._letters_only.toggled.connect(self._update_letters_choices)

        # -- right: Numbers and Units
        right.addSpacing(SECTION_GAP)
        right.addWidget(build_section_header("Numbers and Units", content))
        self._unit_detection = self._add_option(
            right, content, "Better Unit Detection",
            'Reads "5 kg" as "5 Kilograms" and "100 kr" as "100 Crowns".',
        )

        # Both columns keep their natural height, with the spare room below.
        left.addStretch()
        right.addStretch()

        self.refresh()

    def _column(self, columns: QHBoxLayout) -> QVBoxLayout:
        column = QVBoxLayout()
        column.setSpacing(10)
        columns.addLayout(column, 1)
        return column

    def _add_option(
        self, layout: QVBoxLayout, parent: QWidget, label: str, explanation: str, experimental: bool = False
    ) -> QCheckBox:
        """A checkbox with a grey explanation under it. Screen readers read
        the explanation along with the checkbox. experimental adds a bold
        "(Experimental)" after the checkbox's text."""
        box = QVBoxLayout()
        box.setSpacing(2)
        checkbox = QCheckBox(label, parent)
        checkbox.setAccessibleDescription(explanation)
        checkbox.toggled.connect(self._on_changed)
        if experimental:
            # A checkbox's own text can't be partly bold, so the note is a
            # separate label; clicking it ticks the checkbox like its text.
            checkbox.setAccessibleName(f"{label} (Experimental)")
            row = QHBoxLayout()
            row.setSpacing(4)
            row.addWidget(checkbox)
            note = QLabel("(Experimental)", parent)
            note.setStyleSheet("font-weight: bold;")
            note.mousePressEvent = lambda event: checkbox.toggle()
            row.addWidget(note)
            row.addStretch()
            box.addLayout(row)
        else:
            box.addWidget(checkbox)
        explanation_label = QLabel(explanation, parent)
        explanation_label.setWordWrap(True)
        explanation_label.setStyleSheet(SECONDARY_TEXT_STYLE)
        explanation_label.setContentsMargins(EXPLANATION_INDENT, 0, 0, 0)
        box.addWidget(explanation_label)
        layout.addLayout(box)
        return checkbox

    def _update_letters_choices(self) -> None:
        # Only there while the option is on (greyed-out choices only take room).
        for button in self._letters_buttons.values():
            button.setVisible(self._letters_only.isChecked())
        self.updateGeometry()

    def refresh(self) -> None:
        """Show the current layout's settings (e.g. after loading one)."""
        settings = self.text_filters.settings
        self._applying = True
        try:
            self._ignored_words_edit.setPlainText(settings.ignored_words)
            self._char_normalization.setChecked(settings.char_normalization)
            self._ignore_gibberish.setChecked(settings.ignore_gibberish)
            self._letters_only.setChecked(settings.letters_only)
            self._letters_buttons.get(settings.letters_keep, self._letters_buttons[LETTERS]).setChecked(True)
            self._unit_detection.setChecked(settings.unit_detection)
            self._ignore_usernames.setChecked(settings.ignore_usernames)
            self._ignore_already_read.setChecked(settings.ignore_already_read)
        finally:
            self._applying = False
        self._update_letters_choices()

    def _on_changed(self) -> None:
        if self._applying:
            return
        settings = self.text_filters.settings
        settings.ignored_words = self._ignored_words_edit.toPlainText()
        settings.char_normalization = self._char_normalization.isChecked()
        settings.ignore_gibberish = self._ignore_gibberish.isChecked()
        settings.letters_only = self._letters_only.isChecked()
        settings.letters_keep = next(
            (value for value, button in self._letters_buttons.items() if button.isChecked()), LETTERS
        )
        settings.unit_detection = self._unit_detection.isChecked()
        settings.ignore_usernames = self._ignore_usernames.isChecked()
        settings.ignore_already_read = self._ignore_already_read.isChecked()

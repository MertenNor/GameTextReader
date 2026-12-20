"""The boxes a layout's words are written in: the description (with a strip of buttons joined to the top of it, the limits and a counter) and
the short description for the tile. The Submit window and the Reviewer both use them, so they look and work the same. They only hold and
shape the words: what the words are for is up to the window."""
from PySide6.QtCore import Signal
from PySide6.QtGui import QTextCursor
from PySide6.QtWidgets import QFrame, QHBoxLayout, QLabel, QPlainTextEdit, QPushButton, QVBoxLayout, QWidget

from services.layouts import description_markup, layout_catalog_service
from ui.constants import SECONDARY_TEXT_STYLE

DESCRIPTION_PLACEHOLDER = (
    "Write here what the layout is made to do and what the different hotkeys, Text Rules and Automations are used for."
)
SHORT_PLACEHOLDER = "A short description of the layout goes here."
INSERT_HOTKEY_HELP = "Press a hotkey, and it is written into the description where the cursor is. It shows as key caps in the preview."


class DescriptionEditor(QWidget):
    """The description box with its tools: Title, Bullets, Bold, Italic, Divider and Insert Hotkey..., a counter, and a yellow line when a
    limit is close. `edit` is the box itself."""

    trimmed = Signal()  # What was written went past a limit and was cut: the words are not what was typed.

    def __init__(self, hotkey_service=None, parent: QWidget | None = None) -> None:
        """hotkey_service: what listens for the key pressed by Insert Hotkey (none: the button is not there)."""
        super().__init__(parent)
        self._hotkey_service = hotkey_service
        self.edit = QPlainTextEdit(self)
        self.edit.setPlaceholderText(DESCRIPTION_PLACEHOLDER)
        self.edit.setAccessibleName("Description")
        self.edit.setMinimumHeight(110)
        column = QVBoxLayout(self)
        column.setContentsMargins(0, 0, 0, 0)
        column.setSpacing(0)
        # The buttons write the little bit of markup a description may use, so nothing has to be remembered. They sit in a strip that is
        # joined to the top of the box (same edge), so they read as the tools of that box.
        self._toolbar = QFrame(self)
        self._toolbar.setObjectName("descriptionTools")
        self._toolbar.setStyleSheet("#descriptionTools { border: 1px solid #adadad; border-bottom: 0; background-color: #f4f5f6; }")
        toolbar_column = QVBoxLayout(self._toolbar)
        toolbar_column.setContentsMargins(4, 3, 4, 3)
        toolbar_column.setSpacing(2)
        tools = QHBoxLayout()
        tools.setSpacing(2)
        for words, help_text, action in (
            ("Title", "Makes the line the cursor is on a title. Press again to undo it.", lambda: self.toggle_lines("# ")),
            ("Bullets", "Makes the lines you picked bullet points. Press again to undo it.", lambda: self.toggle_lines("- ")),
            ("Bold", "Makes the words you picked bold. Press again to undo it.", lambda: self.toggle_style("**")),
            ("Italic", "Makes the words you picked italic. Press again to undo it.", lambda: self.toggle_style("//")),
            ("Divider", "Puts a line across the description under the line the cursor is on.", self.add_divider),
        ):
            tools.addWidget(self._tool_button(words, help_text, action))
        self.insert_hotkey_button = self._tool_button("Insert Hotkey...", INSERT_HOTKEY_HELP, self._on_insert_hotkey)
        self.insert_hotkey_button.setVisible(hotkey_service is not None)
        tools.addWidget(self.insert_hotkey_button)
        tools.addStretch()
        toolbar_column.addLayout(tools)
        column.addWidget(self._toolbar)
        column.addWidget(self.edit)
        self.count = QLabel("", self)
        self.count.setWordWrap(True)
        self.count.setStyleSheet(SECONDARY_TEXT_STYLE + " font-size: 11px;")
        column.addSpacing(2)
        column.addWidget(self.count)
        # A yellow line that is only there when one of the limits is close.
        self._warning = QLabel("", self)
        self._warning.setWordWrap(True)
        self._warning.setStyleSheet("background-color: #fff4dc; color: #8a5200; font-size: 11px; padding: 4px 8px;")
        self._warning.hide()
        column.addWidget(self._warning)
        self.edit.textChanged.connect(self._keep_in_limits)
        self._keep_in_limits()

    def _tool_button(self, words: str, help_text: str, action) -> QPushButton:
        button = QPushButton(words, self._toolbar)
        button.setMinimumWidth(0)
        button.setStyleSheet(
            "QPushButton { padding: 2px 5px; border: 1px solid transparent; background: transparent; }"
            "QPushButton:hover { border-color: #adadad; background-color: #ffffff; }"
            "QPushButton:pressed { background-color: #e3eef9; }"
        )
        button.setAccessibleDescription(help_text)
        button.setToolTip(help_text)
        button.clicked.connect(lambda _checked=False: action())
        return button

    def toolbar_height(self) -> int:
        """How tall the strip of buttons is (the name of the field is put level with the box under it)."""
        return self._toolbar.sizeHint().height()

    def _space_hotkeys(self) -> None:
        """Two hotkeys written back to back ([[S]][[F]]) get a space between them, so their key caps don't run together."""
        document = self.edit.document()
        if document.isRedoAvailable():
            return  # The person is undoing: putting the space back now would stop them from going further.
        found = document.find("]][[")
        while not found.isNull():
            place = QTextCursor(document)
            place.setPosition(found.selectionStart() + 2)
            self.edit.blockSignals(True)
            place.joinPreviousEditBlock()  # One Undo takes back the typing and the space.
            place.insertText(" ")
            place.endEditBlock()
            self.edit.blockSignals(False)
            found = document.find("]][[")

    def _keep_in_limits(self) -> None:
        """Cuts what is typed down to the limits of a description (so one can't fill the whole panel), and says how much is used."""
        self._space_hotkeys()
        text = self.edit.toPlainText()
        fitted = description_markup.fit_limits(text)
        if fitted != text:
            cursor = self.edit.textCursor()
            position = min(cursor.position(), len(fitted))
            self.edit.blockSignals(True)
            self.edit.setPlainText(fitted)
            self.edit.blockSignals(False)
            cursor.setPosition(position)
            self.edit.setTextCursor(cursor)
            text = fitted
            self.trimmed.emit()
        everything = text.count("\n") + 1 if text else 0
        with_words = sum(1 for line in text.split("\n") if line.strip())
        self.count.setText(f"{len(text)} of {description_markup.MAX_CHARS} characters. {everything} of {description_markup.MAX_TOTAL_LINES} lines")
        # The warning is there only when a limit is close (90 percent), and says which one.
        close = []
        for used, most, what in (
            (len(text), description_markup.MAX_CHARS, "characters"),
            (everything, description_markup.MAX_TOTAL_LINES, "lines"),
            (with_words, description_markup.MAX_LINES, "lines with words"),
        ):
            if used >= most:
                close.append(f"{used} of {most} {what}. Full.")
            elif used >= most * 0.9:
                close.append(f"{used} of {most} {what}.")
        self._warning.setText(" ".join(close))
        self._warning.setVisible(bool(close))

    def _edit_description(self, changed: tuple[str, int, int]) -> None:
        """Puts the text an editing button made in the box as one step (so Undo takes it back), with its selection."""
        text, start, end = changed
        cursor = self.edit.textCursor()
        cursor.beginEditBlock()
        cursor.select(cursor.SelectionType.Document)
        cursor.insertText(text)
        cursor.endEditBlock()
        cursor.setPosition(start)
        cursor.setPosition(end, cursor.MoveMode.KeepAnchor)
        self.edit.setTextCursor(cursor)
        self.edit.setFocus()

    def toggle_lines(self, prefix: str) -> None:
        cursor = self.edit.textCursor()
        self._edit_description(description_markup.toggle_line_prefix(
            self.edit.toPlainText(), cursor.selectionStart(), cursor.selectionEnd(), prefix))

    def toggle_style(self, mark: str) -> None:
        cursor = self.edit.textCursor()
        self._edit_description(description_markup.toggle_wrap(
            self.edit.toPlainText(), cursor.selectionStart(), cursor.selectionEnd(), mark))

    def add_divider(self) -> None:
        self._edit_description(description_markup.insert_divider(self.edit.toPlainText(), self.edit.textCursor().position()))

    def _on_insert_hotkey(self) -> None:
        """Asks for a hotkey and writes it into the description, at the cursor, in the form the panel shows as key caps."""
        from ui.hotkeys.hotkey_capture import HotkeyPicker

        picker = HotkeyPicker(self._hotkey_service, self.window())
        picker.picked.connect(self.insert_hotkey_text)
        picker.start(
            "Insert Hotkey",
            "Press the hotkey, key combination, mouse button or controller button to write into the description, then let go.",
        )

    def insert_hotkey_text(self, hotkey: str) -> None:
        cursor = self.edit.textCursor()
        cursor.insertText(f"[[{description_markup.tag_text(hotkey)}]]")
        self.edit.setTextCursor(cursor)
        self.edit.setFocus()


class ShortEditor(QWidget):
    """The short description for the tile: at most two lines (a new line may be started once) and a number of characters, with a counter.
    `edit` is the box itself."""

    trimmed = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.edit = QPlainTextEdit(self)
        self.edit.setPlaceholderText(SHORT_PLACEHOLDER)
        self.edit.setAccessibleName("Short description for the tile")
        self.edit.setFixedHeight(46)
        self.count = QLabel("", self)
        self.count.setStyleSheet(SECONDARY_TEXT_STYLE + " font-size: 11px;")
        column = QVBoxLayout(self)
        column.setContentsMargins(0, 0, 0, 0)
        column.setSpacing(2)
        column.addWidget(self.edit)
        column.addWidget(self.count)
        self.edit.textChanged.connect(self._keep_in_limits)
        self._keep_in_limits()

    def _keep_in_limits(self) -> None:
        """The short text is at most two lines and no longer than the limit: what is typed past it is cut off."""
        text = self.edit.toPlainText()
        fitted = layout_catalog_service.fit_short(text, typing=True)
        if fitted != text:
            cursor = self.edit.textCursor()
            position = min(cursor.position(), len(fitted))
            self.edit.blockSignals(True)
            self.edit.setPlainText(fitted)
            self.edit.blockSignals(False)
            cursor.setPosition(position)
            self.edit.setTextCursor(cursor)
            text = fitted
            self.trimmed.emit()
        self.count.setText(f"{len(text.strip())} of {layout_catalog_service.SHORT_MAX_CHARS} characters")


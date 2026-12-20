"""The Feedback or Problem window: a bug, an idea or other feedback. "Submit..." opens a second window that shows what will be sent and where
it can go: the developer's feedback form, or a GitHub issue. The work is in services/system/report_service.py."""
import os
import threading
from collections.abc import Callable

from PySide6.QtCore import Qt, QUrl, Signal
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent, QDesktopServices, QGuiApplication
from PySide6.QtWidgets import (
    QButtonGroup, QCheckBox, QDialog, QFormLayout, QHBoxLayout, QLabel, QLineEdit, QMessageBox, QPlainTextEdit, QPushButton, QRadioButton,
    QVBoxLayout, QWidget,
)

from constants import FEEDBACK_FORM_AVAILABLE
from services.system import report_service
from ui.constants import ERROR_TEXT_STYLE, SECONDARY_TEXT_STYLE, SUCCESS_TEXT_STYLE
from ui.widgets.wait_bar import DOWNLOAD_BAR_FILLED, DOWNLOAD_BAR_SIZE, WaitBar

MESSAGE_HINT = "What happened, what you expected, or what you would like."
LOG_WARNING = "The log can contain text the app has read from your screen."
LOG_PRIVACY = ("The log also has file paths, and those can include your Windows user name. With GitHub it is public. "
               "Look through it above before you send.")
SHEET_WORDS = ("Google Sheet", "No account needed. Only the developer sees it.")
GITHUB_WORDS = ("GitHub", "Needs a GitHub account. Your report is public.")
RESULT_STYLE = "font-size: 15px; font-weight: bold; "


class SubmitDialog(QDialog):
    """What will be sent, and a button for each place it can go. How it went is written at the top, and the button that was used is
    greyed out. Accepted: the report is on its way (it was sent, or GitHub was opened)."""

    _done = Signal(str)  # Of the form: "" when it went through, else why not.

    def __init__(self, preview: str, send: Callable[[], None], to_github: Callable[[], bool], parent: QWidget, has_log: bool = False) -> None:
        """send: sends to the form (it runs on its own thread), raising OSError when it didn't go through. to_github: opens the GitHub
        page with the report in it and says whether the log in it was cut short (the whole log is then on the clipboard). has_log:
        the log is part of what is sent."""
        super().__init__(parent)
        self._send, self._to_github = send, to_github
        self._waiting = False
        self._delivered = False
        self.setWindowTitle("Submit")
        self.resize(580, 480)
        column = QVBoxLayout(self)
        column.setSpacing(10)

        self._words = QLabel("This is what will be sent:", self)
        self._words.setWordWrap(True)
        self._words.setStyleSheet("font-weight: bold;")
        column.addWidget(self._words)
        self._preview = QPlainTextEdit(self)
        self._preview.setReadOnly(True)
        self._preview.setPlainText(preview)
        self._preview.setAccessibleName("What will be sent")
        self._preview.setTabChangesFocus(True)
        column.addWidget(self._preview, 1)
        # How it went, in the middle, right over the two buttons.
        self._result = QLabel("", self)
        self._result.setWordWrap(True)
        self._result.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        self._result.hide()
        column.addWidget(self._result)
        self._bar = WaitBar(self, DOWNLOAD_BAR_SIZE, DOWNLOAD_BAR_FILLED)
        self._bar.hide()
        column.addWidget(self._bar, 0, Qt.AlignmentFlag.AlignHCenter)

        if has_log:
            private = QLabel(LOG_PRIVACY, self)
            private.setWordWrap(True)
            private.setStyleSheet(SECONDARY_TEXT_STYLE)
            column.addWidget(private)
        self._choices = QWidget(self)
        choices = QHBoxLayout(self._choices)
        choices.setContentsMargins(0, 0, 0, 0)
        self._sheet = self._choice(SHEET_WORDS, self._on_sheet)
        self._github = self._choice(GITHUB_WORDS, self._on_github)
        self._sheet.setVisible(FEEDBACK_FORM_AVAILABLE)  # No feedback form in a version without private_config.py: GitHub only.
        choices.addWidget(self._sheet)
        choices.addWidget(self._github)
        self._used: set[QPushButton] = set()  # The ways it has gone already: those buttons stay greyed out.
        column.addWidget(self._choices)

        bottom = QHBoxLayout()
        bottom.addStretch()
        self._leave = QPushButton("Back", self)
        self._leave.setAutoDefault(False)
        self._leave.clicked.connect(self.reject)
        bottom.addWidget(self._leave)
        column.addLayout(bottom)
        self._done.connect(self._on_done)
        self._preview.setFocus()

    def _choice(self, words: tuple[str, str], pressed: Callable[[], None]) -> QPushButton:
        """A button of two lines: where it goes, and what that asks of the person."""
        button = QPushButton("\n".join(words), self._choices)
        button.setAutoDefault(False)
        button.setMinimumHeight(52)
        button.setAccessibleName(f"Send with {words[0]}")
        button.setAccessibleDescription(words[1])
        button.clicked.connect(pressed)
        return button

    def _say(self, text: str, style: str) -> None:
        self._result.setText(text)
        self._result.setStyleSheet(RESULT_STYLE + style)
        self._result.show()
        QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self._result, text))

    def _use_up(self, button: QPushButton) -> None:
        """Greys out a button that has done its job. The focus goes to Close first: a focused button that is switched off loses it."""
        self._used.add(button)
        self._leave.setText("Close")
        self._leave.setFocus()
        button.setEnabled(False)

    def _on_sheet(self) -> None:
        if self._waiting:
            return
        self._waiting = True
        self._leave.setFocus()
        self._sheet.setEnabled(False)
        self._bar.show()
        self._bar.set_busy(True)
        self._say("Sending...", "")

        def work() -> None:
            try:
                self._send()
                problem = ""
            except OSError as error:
                problem = f"{error}."
            try:
                self._done.emit(problem)
            except RuntimeError:
                pass  # The program was closed meanwhile.

        threading.Thread(target=work, daemon=True).start()

    def _on_done(self, problem: str) -> None:
        self._waiting = False
        self._bar.set_busy(False)
        self._bar.hide()
        if problem:
            self._sheet.setEnabled(True)  # To try once more.
            self._say(f"Not sent. {problem}", ERROR_TEXT_STYLE)
            return
        self._delivered = True
        self._use_up(self._sheet)
        self._say("Sent! Thank you.", SUCCESS_TEXT_STYLE)
        # Closing the pop-up closes this window and the Feedback window behind it: the report is on its way.
        box = QMessageBox(QMessageBox.Icon.Information, "Report Sent", "Your report was sent. Thank you!", QMessageBox.StandardButton.Close, self)
        box.exec()
        self.accept()

    def _on_github(self) -> None:
        if self._waiting:
            return
        try:
            cut = self._to_github()
        except OSError as error:
            self._say(f"Couldn't open GitHub: {error}", ERROR_TEXT_STYLE)
            return
        self._delivered = True
        self._use_up(self._github)
        if cut:
            self._say("GitHub opened in your browser. The log was too long, so only the end of it is in the message. The whole log is "
                      "on your clipboard: paste it into the message there if it is needed. Press Create to send it.", SUCCESS_TEXT_STYLE)
        else:
            self._say("GitHub opened in your browser. Press Create there to send it.", SUCCESS_TEXT_STYLE)

    def reject(self) -> None:
        """Back, Close or Escape. Nothing happens while it is being sent."""
        if self._waiting:
            return
        if self._delivered:
            self.accept()
        else:
            super().reject()


def open_github(kind: str, name: str, contact: str, message: str) -> bool:
    """Opens the GitHub page with the report (and the end of the log) filled in. Says whether the log was cut short; the whole
    log is then put on the clipboard."""
    address, cut = report_service.issue_address(kind, name, contact, message)
    if cut:
        QGuiApplication.clipboard().setText(report_service.take_section(message, report_service.DEBUG_LOG)[1] or "")
    QDesktopServices.openUrl(QUrl.fromEncoded(address.encode("ascii")))
    return cut


class ReportDialog(QDialog):
    def __init__(self, system_report: Callable[[], str] | None, parent: QWidget | None = None, message: str = "") -> None:
        """message: words to start the message with (for a report that is begun by a button, like "Does it work?" on an add-on)."""
        super().__init__(parent)
        self._system_report = system_report
        self.setWindowTitle("Feedback or Problem")
        self.resize(620, 460)
        column = QVBoxLayout(self)
        form = QFormLayout()
        column.addLayout(form)

        kinds = QHBoxLayout()
        self._kinds = QButtonGroup(self)
        self._kind_values = (report_service.KIND_BUG, report_service.KIND_IDEA, report_service.KIND_FEEDBACK)
        for number, text in enumerate(("Bug", "Idea", "Feedback")):
            button = QRadioButton(text, self)
            button.setAccessibleDescription("What is it?")
            self._kinds.addButton(button, number)
            kinds.addWidget(button)
        self._kinds.button(0).setChecked(True)
        kinds.addStretch()
        form.addRow("What is it?", kinds)

        self._name = QLineEdit(self)
        self._name.setMaxLength(report_service.MAX_NAME_CHARS)
        self._name.setAccessibleName("Name, required")
        form.addRow("Name: *", self._name)
        self._contact = QLineEdit(self)
        self._contact.setMaxLength(report_service.MAX_NAME_CHARS)
        self._contact.setPlaceholderText("Email or username (not required)")
        self._contact.setAccessibleName("Contact, email or username, not required")
        form.addRow("Contact:", self._contact)

        heard_label = QLabel("How did you hear about GameTextReader?", self)
        heard_label.setVisible(FEEDBACK_FORM_AVAILABLE)  # Only the feedback form asks it.
        column.addWidget(heard_label)
        self._heard = QLineEdit(self)
        self._heard.setVisible(FEEDBACK_FORM_AVAILABLE)
        self._heard.setMaxLength(report_service.MAX_NAME_CHARS)
        self._heard.setPlaceholderText("Not required")
        self._heard.setAccessibleName("How did you hear about GameTextReader, not required")
        heard_label.setBuddy(self._heard)
        column.addWidget(self._heard)

        label = QLabel("Your message: *", self)
        column.addWidget(label)
        # Above the box, not inside it: with the log in the box, words inside it would never be seen.
        hint = QLabel(MESSAGE_HINT, self)
        hint.setStyleSheet(SECONDARY_TEXT_STYLE)
        hint.setWordWrap(True)
        column.addWidget(hint)
        self._message = QPlainTextEdit(self)
        self._message.setAccessibleName("Your message, required")
        self._message.setAccessibleDescription(MESSAGE_HINT)
        self._message.setTabChangesFocus(True)
        self._message.setMinimumHeight(90)  # It takes the room the window has to spare.
        label.setBuddy(self._message)
        column.addWidget(self._message, 1)

        log_row = QHBoxLayout()
        log_row.setSpacing(14)
        self._insert_report = QPushButton("Insert System Report", self)
        self._insert_report.setAutoDefault(False)
        self._insert_report.setAccessibleDescription("Adds a report about this computer and the app to your message, under what you wrote")
        self._insert_report.clicked.connect(self._on_insert_report)
        log_row.addWidget(self._insert_report)
        self._include_log = QCheckBox("Include the debug log", self)
        self._include_log.setChecked(True)
        self._include_log.setAccessibleDescription(LOG_WARNING)
        log_row.addWidget(self._include_log)
        log_row.addStretch()
        column.addLayout(log_row)
        warning = QLabel(LOG_WARNING, self)
        warning.setStyleSheet(SECONDARY_TEXT_STYLE)
        warning.setWordWrap(True)
        column.addWidget(warning)

        self._status = QLabel("", self)
        self._status.setWordWrap(True)
        self._status.hide()
        column.addWidget(self._status)

        buttons = QHBoxLayout()
        buttons.addStretch()
        self._submit = QPushButton("Submit...", self)
        self._submit.setAutoDefault(False)
        self._submit.setAccessibleDescription("Shows what will be sent, and lets you choose Google Sheet or GitHub")
        self._submit.clicked.connect(self._on_submit)
        buttons.addWidget(self._submit)
        close = QPushButton("Close", self)
        close.setAutoDefault(False)
        close.clicked.connect(self.reject)
        buttons.addWidget(close)
        column.addLayout(buttons)

        QWidget.setTabOrder(self._message, self._insert_report)
        QWidget.setTabOrder(self._insert_report, self._include_log)
        self._include_log.toggled.connect(self._on_include_log)
        self._on_include_log(True)
        if message:
            self._set_message(message + "\n\n" + self._message.toPlainText())
            self._message.setFocus()
            cursor = self._message.textCursor()
            cursor.setPosition(len(message))
            self._message.setTextCursor(cursor)
        else:
            self._name.setFocus()

    # -- what is in it ----------------------------------------------------------------------------------

    def _kind(self) -> str:
        return self._kind_values[self._kinds.checkedId()]

    def _set_message(self, text: str) -> None:
        """Puts new text in the message box, keeping the cursor in what the person wrote."""
        position = min(self._message.textCursor().position(), len(report_service.own_words(text)))
        self._message.setPlainText(text)
        cursor = self._message.textCursor()
        cursor.setPosition(position)
        self._message.setTextCursor(cursor)
        self._message.verticalScrollBar().setValue(0)

    def _with_sections(self, report: str | None, log: str | None) -> str:
        """What the person wrote, with these parts under it (an empty line is left to write on)."""
        text = report_service.own_words(self._message.toPlainText())
        for title, body in ((report_service.SYSTEM_REPORT, report), (report_service.DEBUG_LOG, log)):
            if body is not None:
                text += "\n\n" + report_service.section(title, body)
        return text

    def _section(self, title: str) -> str | None:
        return report_service.take_section(self._message.toPlainText(), title)[1]

    def _on_include_log(self, include: bool) -> None:
        log = report_service.debug_log() if include else None
        self._set_message(self._with_sections(self._section(report_service.SYSTEM_REPORT), log))

    def _on_insert_report(self) -> None:
        if self._section(report_service.SYSTEM_REPORT) is not None:
            self._say("The system report is in your message already.")
            return
        report = report_service.clean(self._system_report() if self._system_report is not None else "")
        if not report:
            self._say("There is no report to insert.")
            return
        self._set_message(self._with_sections(report, self._section(report_service.DEBUG_LOG)))
        self._say("The system report was added to your message, under what you wrote.")

    def _complete(self) -> bool:
        """Whether the name and the message are written; says what is missing and puts the cursor there."""
        for field, words in ((self._name, "Write your name first."), (self._message, "Write your message first.")):
            text = field.text() if isinstance(field, QLineEdit) else report_service.own_words(field.toPlainText())
            if not text.strip():
                self._say(words, ERROR_TEXT_STYLE)
                field.setFocus()
                return False
        return True

    def _say(self, text: str, style: str = SECONDARY_TEXT_STYLE) -> None:
        self._status.setText(text)
        self._status.setStyleSheet(style)
        self._status.show()
        QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self._status, text))

    # -- sending ----------------------------------------------------------------------------------------

    def _preview_text(self) -> str:
        lines = [
            f"Type: {self._kinds.checkedButton().text()}",
            f"Name and contact: {report_service.contact_words(self._name.text(), self._contact.text())}",
        ]
        if self._heard.text().strip():
            lines.append(f"How you heard about it (Google Sheet only): {self._heard.text().strip()}")
        return "\n".join(lines) + "\n\n" + report_service.message_words(self._message.toPlainText())

    def _open_github(self) -> bool:
        return open_github(self._kind(), self._name.text(), self._contact.text(), self._message.toPlainText())

    def _on_submit(self) -> None:
        if not self._complete():
            return
        self._status.hide()
        values = (self._kind(), self._name.text(), self._contact.text(), self._heard.text(), self._message.toPlainText())
        # This window is greyed out behind the Submit window, and closes with it once the report is on its way.
        veil = QWidget(self)
        veil.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        veil.setStyleSheet("background-color: rgba(60, 66, 74, 120);")
        veil.setGeometry(self.rect())
        veil.show()
        submit = SubmitDialog(self._preview_text(), lambda: report_service.send_to_form(*values), self._open_github, self,
                            has_log=self._section(report_service.DEBUG_LOG) is not None)
        delivered = submit.exec() == QDialog.DialogCode.Accepted
        veil.hide()
        if delivered:
            self.accept()

"""The Help & Info tab: Step-by-Step Guides (the start guides and the Full Written Guide window), sending feedback or a problem and the one-time donation on the left,
fixing problems on the right; Credits and Licenses at the bottom right. The words
of the common problems are in services/system/how_to_use_content.py, shared with the Full Written Guide window."""
import html
import os
from collections.abc import Callable

from PySide6.QtCore import Qt, QUrl, Signal
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QFrame,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QVBoxLayout,
    QWidget,
)

from constants import ISSUES_URL
from logging_config import LOG_PATH
from services.speech.tts_service import SPEED_DEFAULT, SPEED_MAX, SPEED_MIN
from services.system import folders
from services.system.how_to_use_content import PROBLEMS, numbered, pieces, plain_text
from ui.constants import ADD_BUTTON_STYLE, SECONDARY_TEXT_STYLE
from ui.help.credits_dialog import CreditsDialog
from ui.help.guides import BASIC_GUIDES, GUIDES
from ui.support_dialogs import donation_block
from ui.voices.voice_columns import VoiceComboBox
from ui.widgets.fold_section import FoldSection
from ui.widgets.island import build_island
from ui.widgets.locked_notice import LockedClickCover
from ui.widgets.step_slider import StepSlider
from ui.help.report_dialog import ReportDialog


def _with_links(text: str) -> str:
    """A common problem's answer as rich text: where it names a tab, that is a blue link that shows the tab."""
    parts = []
    for piece in pieces(text):
        if piece.kind in ("tab", "section", "show"):
            target = f"show:{piece.target}" if piece.kind == "show" else piece.target
            parts.append(f'<a href="{html.escape(target, quote=True)}" style="color: #1a5fb4;">{html.escape(piece.text)}</a>')
        elif piece.kind == "text":
            parts.append(html.escape(piece.text))
    return "".join(parts)


class HelpInfoPage(QWidget):
    # Full Written Guide was pressed (while it is open already, this brings it forward).
    how_to_use_requested = Signal()
    # A link was pressed: the tab it names should be shown, or ("show:...") the control it is about.
    open_tab_requested = Signal(str)
    # A Start Guide button: the number of the guide to start.
    guide_requested = Signal(int)
    # Read Guide Aloud, its voice or its speed was changed by the person.
    guide_voice_changed = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        # Given by the main window: the text of the report on this computer and the app.
        self.system_report: Callable[[], str] | None = None
        self._wanted_voice = ""  # The saved voice, for when the voices are listed after it.

        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)

        scroll = QScrollArea(self)
        self._scroll = scroll
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QScrollArea.Shape.NoFrame)
        outer.addWidget(scroll)

        content = QWidget(scroll)
        scroll.setWidget(content)

        # Step-by-Step Guides with Feedback and the donation (no box) under it on the left and the fixes on the right, and
        # Credits and Licenses at the bottom right.
        layout = QVBoxLayout(content)
        layout.setContentsMargins(20, 20, 20, 20)
        layout.setSpacing(12)

        columns = QHBoxLayout()
        columns.setSpacing(12)
        left = QVBoxLayout()
        left.setSpacing(12)
        left.setAlignment(Qt.AlignmentFlag.AlignTop)
        right = QVBoxLayout()
        right.setSpacing(12)
        right.setAlignment(Qt.AlignmentFlag.AlignTop)
        columns.addLayout(left, 1)
        columns.addLayout(right, 1)
        layout.addLayout(columns)
        self._build_quick_start(content, left)
        self._build_report(content, left)
        self._build_problems(content, right)

        # The one-time donation (no box) where What's New used to be, under Feedback or Problem.
        donation = donation_block(content, scale=0.78, centered=True)
        if donation is not None:
            left.addSpacing(8)
            left.addWidget(donation, 0, Qt.AlignmentFlag.AlignHCenter)

        layout.addStretch(1)
        credits_row = QHBoxLayout()
        credits_row.addStretch()
        credits_button = QPushButton("Credits and Licenses", content)
        credits_button.setObjectName("creditsButton")
        credits_button.setAccessibleDescription("Who made this app, its license, and the libraries it uses")
        credits_button.clicked.connect(self._show_credits)
        credits_row.addWidget(credits_button)
        layout.addLayout(credits_row)

        self.setLayout(outer)

        # The first control on the page, where keyboard focus lands on entering it.
        self.first_focus_widget = self._first_guide_button

    # -- the islands -------------------------------------------------------------------------------

    def _build_quick_start(self, parent: QWidget, column: QVBoxLayout) -> None:
        _frame, box = build_island(parent, "Step-by-Step Guides", column)
        for number, (title, about) in enumerate(GUIDES[:BASIC_GUIDES], start=1):
            button = self._add_guide_row(parent, box, number, title, about)
            if number == 1:
                self._first_guide_button = button
        # The rest, for later: closed until its line is pressed.
        more_guides = FoldSection("More Guides", parent, line=False)
        more_guides.set_count(len(GUIDES) - BASIC_GUIDES)
        for number, (title, about) in enumerate(GUIDES[BASIC_GUIDES:], start=BASIC_GUIDES + 1):
            self._add_guide_row(more_guides.content, more_guides.body, number, title, about)
        box.addWidget(more_guides)
        # Whether the guides are read out loud, by which voice and how fast. The two are greyed out while it is off.
        aloud = QHBoxLayout()
        aloud.setSpacing(8)
        self._aloud = QCheckBox("Read Guide Aloud", parent)
        self._aloud.setChecked(True)
        self._aloud.setAccessibleDescription("The words of each step of a guide are read out loud")
        switch = QVBoxLayout()
        switch.setSpacing(2)
        switch.addWidget(self._aloud)
        volume = QLabel('(<b>Volume</b> in <a href="Settings" style="color: #1a5fb4;">Settings</a>)', parent)
        volume.setStyleSheet(SECONDARY_TEXT_STYLE)
        volume.setTextFormat(Qt.TextFormat.RichText)
        volume.setTextInteractionFlags(Qt.TextInteractionFlag.TextBrowserInteraction)
        volume.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        volume.setAccessibleName("Change the volume, in Settings")
        volume.linkActivated.connect(lambda _link: self.open_tab_requested.emit("show:volume"))
        switch.addWidget(volume)
        aloud.addLayout(switch)
        pickers = QVBoxLayout()
        pickers.setSpacing(4)
        self._guide_voice = VoiceComboBox(parent)
        self._guide_voice.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self._guide_voice.setMinimumContentsLength(8)
        self._guide_voice.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
        self._guide_voice.setAccessibleName("Voice for the guides")
        pickers.addWidget(self._guide_voice)
        self._guide_speed = StepSlider(SPEED_MIN, SPEED_MAX, 10, 50, parent, "%", "Reading speed for the guides")
        self._guide_speed.set_value(SPEED_DEFAULT)
        pickers.addWidget(self._guide_speed)
        aloud.addLayout(pickers, 1)
        box.addLayout(aloud)
        self._aloud.toggled.connect(self._on_aloud_toggled)
        self._guide_voice.currentIndexChanged.connect(lambda _index: self.guide_voice_changed.emit())
        self._guide_speed.value_changed.connect(lambda _value: self.guide_voice_changed.emit())
        # The guide with everything in it: sections, a search and a voice that reads it out loud.
        line = QFrame(parent)
        line.setFrameShape(QFrame.Shape.HLine)
        line.setStyleSheet("color: #dde1e6;")
        box.addWidget(line)
        more = QHBoxLayout()
        self._how_to_use_button = QPushButton("Full Written Guide", parent)
        self._how_to_use_button.setAccessibleDescription(
            "A window with a guide to every part of the app. It has a search, and a voice that can read it to you"
        )
        self._how_to_use_button.clicked.connect(self.how_to_use_requested)
        note = QLabel("A guide to every part of the app, with a search and a voice that reads it to you.", parent)
        note.setStyleSheet(SECONDARY_TEXT_STYLE)
        note.setWordWrap(True)
        more.addWidget(note, 1)
        more.addWidget(self._how_to_use_button)
        box.addLayout(more)
        # While the window is open the button is greyed out; pressing it then brings the window forward.
        self._how_to_use_cover = LockedClickCover(self._how_to_use_button, self.how_to_use_requested.emit)

    # -- reading the guides aloud --------------------------------------------------------------------

    def _on_aloud_toggled(self, on: bool) -> None:
        self._guide_voice.setEnabled(on)
        self._guide_speed.setEnabled(on)
        self.guide_voice_changed.emit()

    def set_voices(self, voices: list) -> None:
        """The voices to pick from (My Voices). The picked one stays picked; else it is the first."""
        picked = self._guide_voice.currentData() or self._wanted_voice
        self._guide_voice.blockSignals(True)
        self._guide_voice.fill(voices)
        index = self._guide_voice.findData(picked) if picked else -1
        self._guide_voice.setCurrentIndex(max(index, 0) if self._guide_voice.count() else -1)
        self._guide_voice.blockSignals(False)

    def apply_guide_voice(self, on: bool, voice: str, speed: int) -> None:
        """Shows what was saved, without reporting it as a change."""
        self._wanted_voice = voice
        for control in (self._aloud, self._guide_voice, self._guide_speed):
            control.blockSignals(True)
        self._aloud.setChecked(on)
        self._guide_speed.set_value(speed)
        index = self._guide_voice.findData(voice) if voice else -1
        if index >= 0:
            self._guide_voice.setCurrentIndex(index)
        for control in (self._aloud, self._guide_voice, self._guide_speed):
            control.blockSignals(False)
        self._guide_voice.setEnabled(on)
        self._guide_speed.setEnabled(on)

    def guide_voice(self) -> tuple[bool, str | None, int]:
        """(read aloud, the voice, the speed)."""
        return self._aloud.isChecked(), self._guide_voice.currentData(), self._guide_speed.value()

    def _add_guide_row(self, parent: QWidget, box: QVBoxLayout, number: int, title: str, about: str) -> QPushButton:
        row = QHBoxLayout()
        row.setSpacing(10)
        words = QVBoxLayout()
        words.setSpacing(1)
        heading = QLabel(f"{number}. {title}", parent)
        heading.setStyleSheet("font-weight: bold;")
        heading.setWordWrap(True)
        words.addWidget(heading)
        line = QLabel(about, parent)
        line.setStyleSheet(SECONDARY_TEXT_STYLE)
        line.setWordWrap(True)
        words.addWidget(line)
        row.addLayout(words, 1)
        button = QPushButton("Start Guide", parent)
        button.setStyleSheet(ADD_BUTTON_STYLE)
        button.setAccessibleName(f"Start Guide {number}: {title}")
        button.setAccessibleDescription(f"{about} Shows where to click, one step at a time")
        button.clicked.connect(lambda _checked=False, number=number: self.guide_requested.emit(number))
        row.addWidget(button, 0, Qt.AlignmentFlag.AlignVCenter)
        box.addLayout(row)
        return button

    def _build_problems(self, parent: QWidget, column: QVBoxLayout) -> None:
        _frame, box = build_island(parent, "If Something Doesn't Work", column)
        for problem, steps in PROBLEMS:
            fix = "\n".join(numbered(steps))
            heading = QLabel(problem, parent)
            heading.setStyleSheet("font-weight: bold;")
            heading.setWordWrap(True)
            heading.setFocusPolicy(Qt.FocusPolicy.TabFocus)
            answer = QLabel(_with_links(fix).replace("\n", "<br>"), parent)
            answer.setTextFormat(Qt.TextFormat.RichText)
            answer.setTextInteractionFlags(Qt.TextInteractionFlag.TextBrowserInteraction)
            answer.linkActivated.connect(self.open_tab_requested)
            answer.setWordWrap(True)
            answer.setStyleSheet(SECONDARY_TEXT_STYLE)
            answer.setContentsMargins(14, 0, 0, 4)
            answer.setFocusPolicy(Qt.FocusPolicy.TabFocus)
            heading.setAccessibleName(f"{problem} {plain_text(fix)}")
            answer.setAccessibleName(plain_text(fix))
            box.addWidget(heading)
            box.addWidget(answer)

    def _build_report(self, parent: QWidget, column: QVBoxLayout) -> None:
        _frame, box = build_island(parent, "Feedback or Problem?", column)
        note = QLabel("Report a bug, an idea or other feedback from here. The other buttons are for sending things by hand.", parent)
        note.setStyleSheet(SECONDARY_TEXT_STYLE)
        note.setWordWrap(True)
        box.addWidget(note)
        # The two small buttons side by side, and the one that sends a report under them.
        row = QHBoxLayout()
        row.setSpacing(8)
        logs = QPushButton("Open Log Folder", parent)
        logs.setAccessibleDescription("Open the folder with the log file, which shows what the app did")
        logs.clicked.connect(lambda: folders.open_folder(os.path.dirname(LOG_PATH)))
        row.addWidget(logs)
        issues = QPushButton("Open GitHub Issues", parent)
        issues.setAccessibleDescription("Opens the page where problems and questions are sent, in your web browser")
        issues.clicked.connect(lambda: QDesktopServices.openUrl(QUrl(ISSUES_URL)))
        row.addWidget(issues)
        row.addStretch()
        box.addLayout(row)
        report = QPushButton("Send Feedback or Report...", parent)
        report.setStyleSheet(ADD_BUTTON_STYLE)
        report.setAccessibleDescription("A window to send a bug report, an idea or feedback, with the debug log if you want")
        report.clicked.connect(self._show_report)
        self.report_button = report
        box.addWidget(report, 0, Qt.AlignmentFlag.AlignLeft)

    # -- what the buttons do -------------------------------------------------------------------------

    def show_report_button(self) -> None:
        """Scrolls to the Feedback or Problem button and puts the focus on it, so it is seen (and a screen reader reads it)."""
        self._scroll.ensureWidgetVisible(self.report_button, 0, 80)
        self.report_button.setFocus()

    def _show_report(self) -> None:
        """The window for feedback or a problem. It is kept until the next one is opened."""
        self._report_dialog = ReportDialog(self.system_report, self.window())
        self._report_dialog.exec()

    def set_how_to_use_open(self, is_open: bool) -> None:
        """While the Full Written Guide window is open its button is greyed out (so there is only one of it); pressing the
        greyed button brings the window forward. The focus moves to a control that stays first: a focused control
        that is switched off would hand the focus to the sidebar, which switches page."""
        if is_open and self._how_to_use_button.hasFocus():
            credits_button = self.findChild(QPushButton, "creditsButton")
            (credits_button or self).setFocus()
        self._how_to_use_button.setEnabled(not is_open)
        self._how_to_use_cover.set_locked(is_open)
        if not is_open:
            self._how_to_use_button.setFocus()

    def _show_credits(self) -> None:
        CreditsDialog(self.window()).exec()


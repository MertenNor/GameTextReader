"""The window shown the first time the program starts, in a few short steps: what the program reads and sends, what to look for updates
of, pictures on the tabs, and where to find more. Every choice can be changed later in Settings. The
window only collects the answers; MainWindow applies them (see `answers`)."""
import html
import math
import os
from dataclasses import dataclass

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QFont, QIcon
from PySide6.QtWidgets import (
    QCheckBox, QDialog, QFrame, QHBoxLayout, QLabel, QPushButton, QRadioButton, QStackedWidget, QTextBrowser, QVBoxLayout, QWidget,
)

from constants import APP_DOCUMENTS_DIR, APP_ICON_PATH, APP_TITLE, COUNTERS_AVAILABLE, DEVELOPER_FULL_NAME
from ui.constants import SECONDARY_TEXT_STYLE
from ui.help.shortcuts_dialog import build_shortcuts_list
from ui.support_dialogs import donation_block, project_block

PRIVACY_HTML = """
<p>Show GameTextReader where the text is, and a voice reads it to you. In any game or program, on any part of your screen.</p>
<h3>What GameTextReader reads from your computer</h3>
<ul>
<li>The part of the screen you choose, only when you read it.</li>
<li>Text you selected or copied, only for areas that read selected text or the clipboard.</li>
<li>Keys, mouse buttons and controller buttons, only to know when one of your hotkeys is pressed. They are not saved.</li>
</ul>
<h3>Where your things are kept</h3>
<ul>
<li>A folder is made for your settings, layouts and downloads:<br><b>{folder}</b></li>
</ul>
<h3>What leaves your computer</h3>
<ul>
<li>{counters_line}</li>
<li>An online voice, translator or text reader sends the text or the picture to the service you set up, with your own key.</li>
<li>A report is sent only when you press Submit in Feedback or Problem.</li>
</ul>
"""
STEP_NAMES = ("Welcome", "You", "Navigation Keys", "Updates", "Icons", "Done")
KEYS_PAGE = 2  # Shown only to a person who says they use the keyboard.
# The list of steps on the left: a blue that gets a little darker towards the bottom, with white words.
SIDE_STYLE = (
    "QFrame#side { background: qlineargradient(x1:0, y1:0, x2:0, y2:1, stop:0 #539cff, stop:1 #3c70b8); }"
    "QFrame#side QLabel { background: transparent; color: #ffffff; }"
)
STEP_STYLE = "font-size: 15px; padding: 4px 9px;"
CURRENT_STEP_STYLE = STEP_STYLE + " font-weight: bold; background: rgba(255, 255, 255, 45); border-radius: 5px;"
CARD_STYLE = "QFrame#card { background-color: #ffffff; border: 1px solid #b9c7d6; border-radius: 8px; }"
EMOJI_FONTS = ["Segoe UI Emoji", "Apple Color Emoji", "Noto Color Emoji"]


@dataclass
class FirstStartAnswers:
    check_app: bool = True
    check_addons: bool = True
    check_voices: bool = False
    check_layouts: bool = True
    icons: str = "off"  # "off", "left" or "right"


class FirstStartDialog(QDialog):
    open_requested = Signal(str)  # A tab to show behind the window ("Settings" or "Help & Info"); the window stays.

    def __init__(self, preview_tabs: list[tuple[str, str]], parent: QWidget | None = None) -> None:
        """preview_tabs: (name, picture) of the first tabs of the sidebar, for the preview of the pictures on the tabs."""
        super().__init__(parent)
        self.setWindowTitle(f"Welcome to {APP_TITLE}")
        self.setWindowIcon(QIcon(APP_ICON_PATH))
        self.resize(740, 510)
        self.answers = FirstStartAnswers()
        self._preview_tabs = preview_tabs
        whole = QHBoxLayout(self)
        whole.setContentsMargins(0, 0, 0, 0)
        whole.setSpacing(0)
        whole.addWidget(self._side_panel())
        column = QVBoxLayout()
        column.setContentsMargins(22, 16, 22, 14)
        column.setSpacing(8)
        whole.addLayout(column, 1)
        self._pages = QStackedWidget(self)
        column.addWidget(self._pages, 1)
        self._pos = 0  # Where we are in the steps that are shown (see _steps).
        for build in (self._welcome_page, self._you_page, self._keys_page, self._updates_page, self._icons_page, self._done_page):
            self._pages.addWidget(build())

        buttons = QHBoxLayout()
        self._project = project_block(self)  # On the first step only.
        buttons.addWidget(self._project, 0, Qt.AlignmentFlag.AlignBottom)
        buttons.addStretch()
        self._back = QPushButton("Back", self)
        self._back.clicked.connect(lambda: self._go(self._pos - 1))
        buttons.addWidget(self._back, 0, Qt.AlignmentFlag.AlignBottom)
        self._next = QPushButton("Next", self)
        self._next.setDefault(True)
        self._next.clicked.connect(lambda: self._go(self._pos + 1))
        buttons.addWidget(self._next, 0, Qt.AlignmentFlag.AlignBottom)
        # On the last step it takes the place of Next, with Back at its left. Pressing it closes the window; the program then asks
        # whether to be shown around (see MainWindow).
        self._finish = QPushButton("Finish", self)
        self._finish.setDefault(True)
        self._finish.clicked.connect(self._on_finish)
        self.finished_by_button = False  # Told apart from the close box: only Finish leads to the question about being shown around.
        buttons.addWidget(self._finish, 0, Qt.AlignmentFlag.AlignBottom)
        column.addLayout(buttons)
        self._go(0)

    def _side_panel(self) -> QFrame:
        """The program's picture and name, and the steps with the one that is shown marked."""
        self._side = QFrame(self)
        self._side.setObjectName("side")
        self._side.setStyleSheet(SIDE_STYLE)
        self._side.setFixedWidth(182)
        box = QVBoxLayout(self._side)
        box.setContentsMargins(8, 20, 8, 14)
        box.setSpacing(2)
        picture = QLabel(self._side)
        picture.setPixmap(QIcon(APP_ICON_PATH).pixmap(96, 96))
        picture.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        box.addWidget(picture)
        name = QLabel(APP_TITLE, self._side)
        name.setStyleSheet("font-size: 17px; font-weight: bold;")
        name.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        box.addSpacing(6)
        box.addWidget(name)
        box.addSpacing(14)
        self._step_labels = [QLabel(step, self._side) for step in STEP_NAMES]
        for label in self._step_labels:
            box.addWidget(label)
        box.addStretch()
        credit = QLabel(f"Developed by:&nbsp;<b>{html.escape(DEVELOPER_FULL_NAME).replace(chr(32), chr(160))}</b><br>using Claude Code", self._side)
        credit.setTextFormat(Qt.TextFormat.RichText)
        credit.setWordWrap(True)
        credit.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        credit.setStyleSheet("font-size: 11px;")
        box.addWidget(credit)
        return self._side

    def _draw_steps(self) -> None:
        """Marks the step that is shown, ticks the ones before it, and lists the keys step only for a keyboard user."""
        steps = self._steps()
        current = steps[self._pos]
        for index, label in enumerate(self._step_labels):
            label.setVisible(index in steps)
            label.setText(("<span style=\"color: #a5f3a5; font-weight: bold;\">\u2713</span> " if index < current else "") + STEP_NAMES[index])
            label.setStyleSheet(CURRENT_STEP_STYLE if index == current else STEP_STYLE)
        self._side.setAccessibleName(f"Step {self._pos + 1} of {len(steps)}: {STEP_NAMES[current]}")

    # -- the steps -----------------------------------------------------------------------------------

    @staticmethod
    def _heading(text: str, parent: QWidget) -> QLabel:
        label = QLabel(text, parent)
        label.setStyleSheet("font-size: 20px; font-weight: bold;")
        label.setWordWrap(True)
        label.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        return label

    @staticmethod
    def _grey(text: str, parent: QWidget) -> QLabel:
        label = QLabel(text, parent)
        label.setWordWrap(True)
        label.setStyleSheet(SECONDARY_TEXT_STYLE)
        return label

    def _page(self) -> tuple[QWidget, QVBoxLayout]:
        page = QWidget(self)
        box = QVBoxLayout(page)
        box.setContentsMargins(0, 4, 0, 0)
        box.setSpacing(8)
        return page, box

    def _welcome_page(self) -> QWidget:
        page, box = self._page()
        box.addWidget(self._heading("Welcome!", page))
        text = self._welcome_text = QTextBrowser(page)
        text.setAccessibleName("What the program reads and sends")
        text.setHtml(PRIVACY_HTML.format(folder=html.escape(os.path.normpath(APP_DOCUMENTS_DIR)), counters_line="An anonymous download count. You can turn it off in Settings." if COUNTERS_AVAILABLE else "Nothing is sent on its own."))
        box.addWidget(text, 1)
        return page

    def _you_page(self) -> QWidget:
        page, box = self._page()
        box.addWidget(self._heading("How do you move around the program?", page))
        box.addWidget(self._grey("Pick what is closest. If you use the keyboard, the next step shows the keys that help.", page))
        self._mouse = QRadioButton("With a mouse", page)
        self._mouse.setChecked(True)
        self._mouse.setAccessibleDescription("Click on things")
        box.addWidget(self._mouse)
        line = self._grey("Click on things.", page)
        line.setContentsMargins(24, 0, 0, 10)
        box.addWidget(line)
        self._keyboard = QRadioButton("With the keyboard", page)
        self._keyboard.toggled.connect(lambda _on: self._draw_steps())
        self._keyboard.setAccessibleDescription(
            "Use Tab, the arrow keys and a few shortcuts. The next step shows them, with the key names of the keyboard layout set in Windows")
        box.addWidget(self._keyboard)
        line = self._grey("Use Tab, the arrow keys and a few shortcuts. Their key names follow the keyboard layout set in Windows.", page)
        line.setContentsMargins(24, 0, 0, 10)
        box.addWidget(line)
        box.addWidget(self._grey("You can change how you move around at any time. These keys are also on the My Layouts tab, behind the No Mouse? Use These Keys button.", page))
        box.addStretch()
        return page

    def _keys_page(self) -> QWidget:
        page, box = self._page()
        box.addWidget(self._heading("Keys for moving around", page))
        box.addWidget(build_shortcuts_list(page, with_note=False), 1)
        return page

    def _steps(self) -> list[int]:
        """The pages that are shown, in order: the list of keys only for a person who uses the keyboard."""
        return [index for index in range(self._pages.count()) if index != KEYS_PAGE or self._keyboard.isChecked()]

    def _updates_page(self) -> QWidget:
        page, box = self._page()
        box.addWidget(self._heading("Look for updates?", page))
        box.addWidget(self._grey(f"{APP_TITLE} can look for newer versions when it starts. Nothing is downloaded or installed without "
                                 "asking you. Pick what it should look at:", page))
        card = QFrame(page)
        card.setObjectName("card")
        card.setStyleSheet(CARD_STYLE)
        inner = QVBoxLayout(card)
        inner.setContentsMargins(14, 10, 14, 10)
        self._update_boxes = {}
        for key, title, about, on in (
            ("app", APP_TITLE, "A new version of the program.", True),
            ("addons", "Installed add-ons", "Newer versions of the add-ons you have installed.", True),
            ("voices", "Installed voices", "New voices for your voice engines, and newer files for the voices you have downloaded.", False),
            ("layouts", "Installed layouts", "Newer versions of the layouts you have downloaded.", True),
        ):
            check = QCheckBox(title, card)
            check.setChecked(on)
            check.setStyleSheet("font-weight: bold;")
            check.setAccessibleDescription(about)
            inner.addWidget(check)
            line = self._grey(about, card)
            line.setContentsMargins(24, 0, 0, 6)
            inner.addWidget(line)
            self._update_boxes[key] = check
        box.addWidget(card)
        box.addWidget(self._grey("You can also press Check Now in Settings, under Updates, at any time.", page))
        box.addStretch()
        return page

    def _icons_page(self) -> QWidget:
        page, box = self._page()
        box.addWidget(self._heading("Icons on the tabs?", page))
        box.addWidget(self._grey("The tabs on the left can have a small icon next to their names. Pick what you like: the preview shows it.", page))
        row = QHBoxLayout()
        row.setSpacing(30)
        choices = QVBoxLayout()
        choices.setSpacing(0)
        self._icon_choices = {}
        for key, title, about in (
            ("off", "No icons", "Just the names."), ("left", "Icons on the left", "Before each name."),
            ("right", "Icons on the right", "After each name."),
        ):
            radio = QRadioButton(title, page)
            radio.setAccessibleDescription(about)
            radio.setChecked(key == "off")
            radio.toggled.connect(lambda checked, key=key: checked and self._draw_preview(key))
            choices.addWidget(radio)
            line = self._grey(about, page)
            line.setContentsMargins(24, 0, 0, 14)
            choices.addWidget(line)
            self._icon_choices[key] = radio
        choices.addStretch()
        row.addLayout(choices)
        self._preview = QFrame(page)
        self._preview.setObjectName("card")
        self._preview.setStyleSheet(CARD_STYLE)
        self._preview.setFixedWidth(230)
        self._preview.setAccessibleName("Preview of the tabs")
        self._preview_rows = QVBoxLayout(self._preview)
        self._preview_rows.setContentsMargins(8, 8, 8, 8)
        self._preview_rows.setSpacing(2)
        row.addWidget(self._preview, 0, Qt.AlignmentFlag.AlignTop)
        row.addStretch()
        box.addLayout(row)
        box.addStretch()
        self._draw_preview("off")
        return page

    def _draw_preview(self, mode: str) -> None:
        """The first tabs of the sidebar as they would look: no icons, or icons before or after the names."""
        while self._preview_rows.count():
            item = self._preview_rows.takeAt(0)
            old = item.widget()
            if old is not None:
                old.hide()  # (deleteLater alone leaves it painted until the next event.)
                old.setParent(None)
                old.deleteLater()
        for index, (name, picture) in enumerate(self._preview_tabs):
            tab = QFrame(self._preview)
            tab.setFixedHeight(38)
            tab.setStyleSheet("QFrame { background-color: #eef4fb; border: 1px solid #c3d4e8; border-radius: 5px; }" if index == 1
                              else "QFrame { background: transparent; border: none; }")
            line = QHBoxLayout(tab)
            line.setContentsMargins(10, 0, 10, 0)
            label = QLabel(name, tab)
            label.setStyleSheet("font-size: 15px; font-weight: 600; background: transparent; border: none;")
            if mode == "off":
                line.addWidget(label, 1)  # No icon at all (not even a hidden one: a label that is not in the layout still shows).
            else:
                icon = QLabel(picture, tab)
                font = QFont()
                font.setFamilies(EMOJI_FONTS)
                font.setPointSize(11)
                icon.setFont(font)
                icon.setStyleSheet("background: transparent; border: none;")
                icon.setAccessibleName("")
                if mode == "left":
                    line.addWidget(icon)
                    line.addWidget(label, 1)
                else:
                    line.addWidget(label, 1)
                    line.addWidget(icon)
            self._preview_rows.addWidget(tab)
        self._preview_rows.addStretch()

    def _done_page(self) -> QWidget:
        page, box = self._page()
        box.addWidget(self._heading("You're ready!", page))
        card = QFrame(page)
        card.setObjectName("card")
        card.setStyleSheet(CARD_STYLE)
        inner = QVBoxLayout(card)
        inner.setContentsMargins(14, 10, 14, 10)
        inner.setSpacing(10)
        for words, about, tab in (
            ("Change these and more in Settings.", "Updates, tab icons, hotkeys, alerts, voices and what is counted.", "Settings"),
            ("Need help, or found a bug?", "Help & Info has Step-by-Step Guides, fixes for common problems, and Feedback or Problem.", "Help & Info"),
        ):
            row = QHBoxLayout()
            text = QVBoxLayout()
            first = QLabel(words, card)
            first.setStyleSheet("font-weight: bold;")
            first.setFocusPolicy(Qt.FocusPolicy.TabFocus)
            text.addWidget(first)
            text.addWidget(self._grey(about, card))
            row.addLayout(text, 1)
            go = QPushButton("Open " + tab.replace("&", "&&"), card)  # (A single & would be taken as a shortcut letter.)
            go.setAccessibleDescription(f"Shows the {tab} tab behind this window. This window stays open until you close it")
            go.clicked.connect(lambda _checked=False, tab=tab: self._show_behind(tab))
            row.addWidget(go, 0, Qt.AlignmentFlag.AlignTop)
            inner.addLayout(row)
        box.addWidget(card)
        box.addWidget(self._grey("The first thing to do: open the Add-ons tab and make sure an OCR engine is Enabled. Then add a Read Area.", page))
        box.addStretch()
        donation = donation_block(page, scale=0.6, centered=True, title_size=12)
        if donation is not None:
            box.addWidget(donation, 0, Qt.AlignmentFlag.AlignHCenter)
        box.addStretch()
        return page

    # -- moving between them -------------------------------------------------------------------------

    def _go(self, position: int) -> None:
        steps = self._steps()
        last = len(steps) - 1
        self._pos = max(0, min(last, position))
        page = steps[self._pos]
        self._pages.setCurrentIndex(page)
        self._draw_steps()
        self._project.setVisible(page == 0)
        self._back.setVisible(self._pos > 0)
        self._next.setVisible(self._pos < last)
        self._finish.setVisible(self._pos == last)
        self._focus_first_control(self._pages.currentWidget())

    def showEvent(self, event) -> None:
        super().showEvent(event)
        QTimer.singleShot(0, self._fit_welcome_text)
        QTimer.singleShot(0, lambda: self._focus_first_control(self._pages.currentWidget()))  # The first step too: it is shown only now.

    def _fit_welcome_text(self) -> None:
        """Makes the window tall enough for the first step's text to show whole, without a scroll bar. How tall that is depends on the
        computer's font and text size and on the length of the folder's path; a screen that is too low still gets the scroll bar."""
        view = self._welcome_text.viewport()
        document = self._welcome_text.document()
        document.setTextWidth(view.width())
        missing = math.ceil(document.size().height()) - view.height()
        if missing > 0:
            screen = self.screen().availableGeometry()
            self.resize(self.width(), min(self.height() + missing + 4, screen.height() - 40))

    def _focus_first_control(self, page: QWidget) -> None:
        """The focus goes to the first control of the step (the text to read, the first tick), so Tab then goes down through it and on to
        Back and Next; a step is not entered at its buttons with its own controls behind them."""
        controls = [w for w in page.findChildren(QWidget)
                    if w.isVisible() and w.isEnabled() and bool(w.focusPolicy() & Qt.FocusPolicy.TabFocus) and w.width() > 2 and w.height() > 2]
        if controls:
            first = min(controls, key=lambda w: (w.mapTo(self, w.rect().topLeft()).y(), w.mapTo(self, w.rect().topLeft()).x()))
            first.setFocus(Qt.FocusReason.TabFocusReason)
        else:
            (self._next if self._next.isVisible() else self._finish).setFocus()

    def _on_finish(self) -> None:
        self.finished_by_button = True
        self.accept()

    def _show_behind(self, tab: str) -> None:
        self._collect()
        self.open_requested.emit(tab)

    def _collect(self) -> None:
        """What is ticked and picked now, into `answers`."""
        self.answers.check_app = self._update_boxes["app"].isChecked()
        self.answers.check_addons = self._update_boxes["addons"].isChecked()
        self.answers.check_voices = self._update_boxes["voices"].isChecked()
        self.answers.check_layouts = self._update_boxes["layouts"].isChecked()
        self.answers.icons = next((key for key, radio in self._icon_choices.items() if radio.isChecked()), "off")

    def done(self, result: int) -> None:
        """However the window closes (a button on the last step or the close box), what is chosen is kept."""
        self._collect()
        super().done(QDialog.DialogCode.Accepted)

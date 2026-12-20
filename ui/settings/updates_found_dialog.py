"""The pop-up that opens when the start-up check found something newer: the app, add-ons or voices."""
from dataclasses import dataclass, field

from PySide6.QtCore import Qt, QUrl
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent, QDesktopServices, QIcon, QPixmap
from PySide6.QtWidgets import QDialog, QFrame, QHBoxLayout, QLabel, QPushButton, QTextBrowser, QVBoxLayout, QWidget

from ui.settings.release_notes_view import show_markdown
from constants import APP_ICON_PATH, APP_TITLE, APP_VERSION, RELEASES_URL
from services.system import self_update_service
from ui.constants import GREEN_BUTTON_STYLE, SECONDARY_TEXT_STYLE
from ui.support_dialogs import donation_block
from ui.widgets.sizes import format_size


# What each part is called in the heading: "Add-on and Voice updates are available".
SINGULAR = {"Add-ons": "Add-on", "Voices": "Voice", "Layouts": "Layout"}


@dataclass
class UpdatePart:
    """What one check found."""

    title: str  # "GameTextReader", "Add-ons" or "Voices".
    text: str  # "Update Available: 0.1.1".
    level: str  # "ok", "update", "critical" or "error".
    lines: list[str] = field(default_factory=list)  # More on it: the release notes, names.
    latest: str = ""  # For the app: the newest version.
    action: str = ""  # A button for this part that takes the person to where it is done ("Download or Add Voices...").
    release: object = None  # For the app: its newest release (what a self-update downloads).


CHIP_STYLE = "background-color: #eef2f6; border: 1px solid #d3dbe4; border-radius: 11px; padding: 1px 9px; font-weight: bold;"
NEW_CHIP_STYLE = "background-color: #e2f4e5; border: 1px solid #a8d5ae; border-radius: 11px; padding: 1px 9px; font-weight: bold; color: #1f5d24;"
CARD_STYLE = "QFrame#updateCard { background-color: #ffffff; border: 1px solid #d3dbe4; border-radius: 8px; }"
SIDE_WIDTH = 260


class UpdatesFoundDialog(QDialog):
    """The notes of the new version of the app fill the window (one scroll area, and only that one); what else has an update (add-ons,
    voices, layouts) is in small cards at the right, each with its own button when there is somewhere to go."""

    def __init__(self, parts: list[UpdatePart], parent: QWidget | None = None) -> None:
        """parts: what the check found (only the parts with an update)."""
        super().__init__(parent)
        self.setWindowTitle("Update Available")
        self.setWindowIcon(QIcon(APP_ICON_PATH))
        self.chosen = ""  # The title of the part whose action button was pressed.
        self.install_app = False  # Update Now was pressed: the program should download the new version and install it.
        self.skip_version = False  # Skip This Version was pressed: the start-up check leaves this version alone.
        app_part = next((part for part in parts if part.title == APP_TITLE), None)
        others = [part for part in parts if part is not app_part]
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 18, 20, 14)
        layout.setSpacing(12)

        # The top: the program's icon, what this is, and the versions.
        top = QHBoxLayout()
        top.setSpacing(14)
        icon = QLabel(self)
        icon.setPixmap(QPixmap(APP_ICON_PATH).scaled(54, 54, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))
        icon.setAccessibleName("")
        top.addWidget(icon, 0, Qt.AlignmentFlag.AlignTop)
        words = QVBoxLayout()
        words.setSpacing(4)
        names = [SINGULAR.get(part.title, part.title) for part in others]
        if app_part:
            heading_text = f"A new version of {APP_TITLE} is available!"
        elif len(names) == 1:
            heading_text = f"{names[0]} updates are available"
        else:
            heading_text = f"{', '.join(names[:-1])} and {names[-1]} updates are available"
        heading = QLabel(heading_text, self)
        heading.setStyleSheet("font-size: 19px; font-weight: bold;")
        heading.setWordWrap(True)
        heading.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        words.addWidget(heading)
        if app_part:
            versions = QHBoxLayout()
            versions.setSpacing(8)
            now_chip = QLabel(APP_VERSION, self)
            now_chip.setStyleSheet(CHIP_STYLE)
            now_chip.setAccessibleName(f"You have version {APP_VERSION}")
            new_chip = QLabel(app_part.latest, self)
            new_chip.setStyleSheet(NEW_CHIP_STYLE)
            new_chip.setAccessibleName(f"Latest version {app_part.latest}")
            arrow = QLabel("\u2192", self)
            arrow.setAccessibleName("")
            versions.addWidget(now_chip)
            versions.addWidget(arrow)
            versions.addWidget(new_chip)
            release = app_part.release
            more = [text for text in (
                f"released {release.date}" if getattr(release, "date", "") else "",
                format_size(release.exe_size) if getattr(release, "exe_size", 0) else "",
            ) if text]
            if more:
                about = QLabel(", ".join(more), self)
                about.setStyleSheet(SECONDARY_TEXT_STYLE)
                versions.addWidget(about)
            versions.addStretch()
            words.addLayout(versions)
        top.addLayout(words, 1)
        layout.addLayout(top)

        # The middle: the notes (one scroll area) and, at the right, what else has an update.
        middle = QHBoxLayout()
        middle.setSpacing(14)
        if app_part:
            self._notes = QTextBrowser(self)
            self._notes.setAccessibleName("What's new")
            self._notes.setOpenExternalLinks(True)
            self._notes.setStyleSheet("QTextBrowser { background-color: #fcfdfe; border: 1px solid #b9c7d6; border-radius: 8px; padding: 10px; }")
            show_markdown(self._notes, "\n\n".join(app_part.lines) or "No notes were written for this version.")
            middle.addWidget(self._notes, 1)
        if True:  # Always there: the cards (when add-ons, voices or layouts have updates) and always the Buy me a coffee picture.
            side = QVBoxLayout()
            side.setSpacing(10)
            for part in others:
                side.addWidget(self._card(part))
            side.addStretch()
            # The Buy me a coffee picture at the bottom of this column (the same as in the welcome window).
            donation = donation_block(self, scale=0.7, centered=True, title_size=12)
            if donation is not None:
                side.addWidget(donation, 0, Qt.AlignmentFlag.AlignHCenter)
            holder = QWidget(self)
            holder.setLayout(side)
            side.setContentsMargins(0, 0, 0, 0)
            if app_part:
                holder.setFixedWidth(SIDE_WIDTH)
            middle.addWidget(holder, 0 if app_part else 1)
        layout.addLayout(middle, 1)

        # The bottom: the buttons.
        buttons = QHBoxLayout()
        buttons.addStretch()
        if app_part:
            download = QPushButton("Go to download page", self)
            download.setAccessibleDescription(f"Open the page with the newest version of {APP_TITLE} on GitHub, in your web browser")
            download.clicked.connect(lambda: QDesktopServices.openUrl(QUrl(RELEASES_URL)))
            buttons.addWidget(download)
        if app_part and app_part.level != "critical":
            skip = QPushButton("Skip This Version", self)
            skip.setAccessibleDescription(f"Close this window, and do not announce version {app_part.latest} again at start. A newer version is still announced")
            skip.clicked.connect(self._skip)
            buttons.addWidget(skip)
        close = QPushButton("Later", self)
        close.setAccessibleDescription("Close this window. You can come back to it with Latest Changes in Settings")
        close.clicked.connect(self.accept)
        buttons.addWidget(close)
        if app_part and self_update_service.can_update(app_part.release):
            install = QPushButton("Update Now", self)
            install.setStyleSheet(GREEN_BUTTON_STYLE)
            install.setDefault(True)
            install.setAccessibleDescription(
                f"Download {APP_TITLE} {app_part.latest}, check it, and install it. The program closes and starts again by itself")
            install.clicked.connect(self._install)
            buttons.addWidget(install)
        else:
            close.setDefault(True)
        layout.addLayout(buttons)

        if app_part:
            self.setMinimumSize(720, 460)
            self.resize(980, 580)
        else:
            self.resize(480, 260 + 130 * len(others))
        (self._notes if app_part else close).setFocus()
        QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, "Update Available"))

    def _card(self, part: UpdatePart) -> QFrame:
        """What else has an update: its name, what is new in a line or two, and its button when there is somewhere to go."""
        card = QFrame(self)
        card.setObjectName("updateCard")
        card.setStyleSheet(CARD_STYLE)
        box = QVBoxLayout(card)
        box.setContentsMargins(12, 10, 12, 10)
        box.setSpacing(4)
        title = QLabel(f"{SINGULAR.get(part.title, part.title)} Updates:", card)
        title.setStyleSheet("font-weight: bold; font-size: 14px; border: none; background: transparent;")
        box.addWidget(title)
        # The lines are Markdown: "- Kokoro: 1.0 -> 1.1", "New voices:" with its list, "### Piper".
        markdown = ""
        for line in part.lines:
            list_item = line.lstrip().startswith("- ")
            markdown += ("\n" if list_item and markdown.rstrip().rsplit("\n", 1)[-1].lstrip().startswith("- ") else "\n\n") + line if markdown else line
        detail = QLabel(markdown, card)
        detail.setTextFormat(Qt.TextFormat.MarkdownText)
        detail.setWordWrap(True)
        detail.setStyleSheet(SECONDARY_TEXT_STYLE + " border: none; background: transparent;")
        detail.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        detail.setAccessibleName(f"{part.title}: {part.text}")
        box.addWidget(detail)
        if part.action:
            action = QPushButton(part.action, card)
            action.setAccessibleName(f"{part.action} {part.title}")
            action.setAccessibleDescription(f"Close this window and go to where the {part.title.lower()} are updated")
            action.clicked.connect(lambda _checked=False, title=part.title: self._choose(title))
            box.addWidget(action, 0, Qt.AlignmentFlag.AlignLeft)
        return card

    def _skip(self) -> None:
        self.skip_version = True
        self.accept()

    def _install(self) -> None:
        self.install_app = True
        self.accept()

    def _choose(self, title: str) -> None:
        self.chosen = title
        self.accept()

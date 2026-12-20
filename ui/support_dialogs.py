"""The rare support reminder, and the Buy me a coffee block that the welcome window, the update window and Help & Info share."""
from PySide6.QtCore import QSize, Qt, QUrl
from PySide6.QtGui import QDesktopServices, QIcon, QPixmap
from PySide6.QtWidgets import QCheckBox, QDialog, QHBoxLayout, QLabel, QPushButton, QVBoxLayout, QWidget

from constants import APP_ICON_PATH, APP_TITLE, PROJECT_IMAGE, PROJECT_URL, SUPPORT_LINKS
from ui.constants import SECONDARY_TEXT_STYLE
from ui.widgets.growing_image_button import GrowingImageButton

COFFEE_URL, COFFEE_IMAGE = next(((url, image) for image, name, url in SUPPORT_LINKS if "coffee" in name.lower()), ("", ""))


def donation_block(parent: QWidget, with_title: bool = True, scale: float = 0.5, centered: bool = False, right: bool = False,
                   title_size: int = 11) -> QWidget | None:
    """A small block: what it is, the Buy me a coffee picture (a button), and a line that says so. None without a support link. The
    welcome window, the thank-you window and the update window all show it, so it is the same everywhere."""
    if not COFFEE_URL:
        return None
    block = QWidget(parent)
    box = QVBoxLayout(block)
    box.setContentsMargins(0, 0, 0, 0)
    box.setSpacing(0)
    side = Qt.AlignmentFlag.AlignHCenter if centered else Qt.AlignmentFlag.AlignRight if right else Qt.AlignmentFlag.AlignLeft
    if with_title:
        donate = QLabel("Consider a one-time donation via:", block)
        donate.setStyleSheet(f"font-weight: bold; font-size: {title_size}px;")
        donate.setAlignment(side)
        box.addWidget(donate)
    picture = QPixmap(COFFEE_IMAGE)
    coffee = GrowingImageButton(picture, QSize(round(picture.width() * scale), round(picture.height() * scale)), block)
    coffee.setAccessibleName("Buy me a coffee, one-time donation")
    coffee.setToolTip("Buy me a coffee (opens your web browser)")
    coffee.clicked.connect(lambda: QDesktopServices.openUrl(QUrl(COFFEE_URL)))
    box.addWidget(coffee, 0, side)
    hint = QLabel("(Yes, the picture above is a button)", block)
    hint.setStyleSheet(SECONDARY_TEXT_STYLE + " font-size: 10px;")
    hint.setAlignment(side)
    box.addWidget(hint)
    return block


def project_block(parent: QWidget, scale: float = 0.5, title_size: int = 11) -> QWidget:
    """The button to the program's page, laid out like the donation block so the two can stand side by side."""
    block = QWidget(parent)
    box = QVBoxLayout(block)
    box.setContentsMargins(0, 0, 0, 0)
    box.setSpacing(0)
    title = QLabel("Visit the project on GitHub:", block)
    title.setStyleSheet(f"font-weight: bold; font-size: {title_size}px;")
    box.addWidget(title)
    picture = QPixmap(PROJECT_IMAGE)
    github = GrowingImageButton(picture, QSize(round(picture.width() * scale), round(picture.height() * scale)), block)
    github.setAccessibleName("Visit the project on GitHub")
    github.setToolTip("The project page on GitHub (opens your web browser)")
    github.clicked.connect(lambda: QDesktopServices.openUrl(QUrl(PROJECT_URL)))
    box.addWidget(github, 0, Qt.AlignmentFlag.AlignLeft)
    return block


class _ThankYouDialog(QDialog):
    def __init__(self, title: str, parent: QWidget | None) -> None:
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setWindowIcon(QIcon(APP_ICON_PATH))
        self.column = QVBoxLayout(self)
        self.column.setContentsMargins(20, 16, 20, 14)
        self.column.setSpacing(6)
        self.close_button = QPushButton("Close", self)
        self.close_button.setDefault(True)
        self.close_button.clicked.connect(self.accept)

    def donation_block(self, with_title: bool = True, scale: float = 0.5, centered: bool = False) -> QWidget | None:
        return donation_block(self, with_title, scale, centered)

    def finish(self, bottom_left: QWidget | None) -> None:
        """The last row: what goes in the bottom left corner, and Close at the right."""
        row = QHBoxLayout()
        if bottom_left is not None:
            row.addWidget(bottom_left, 0, Qt.AlignmentFlag.AlignBottom)
        row.addStretch()
        row.addWidget(self.close_button, 0, Qt.AlignmentFlag.AlignBottom)
        self.column.addLayout(row)
        self.close_button.setFocus()


class SupportReminderDialog(_ThankYouDialog):
    """A small window that comes very rarely. `stop_showing` is whether "Don't show this again" was ticked."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(f"Thank You for Using {APP_TITLE}", parent)
        self.show_feedback = False  # The link was pressed: the program should show where the Feedback or Problem button is.
        self.resize(480, 300)
        thanks = QLabel(f"Thank you for using {APP_TITLE}!", self)
        thanks.setStyleSheet("font-size: 17px; font-weight: bold;")
        thanks.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        self.column.addWidget(thanks)
        bugs = QLabel(
            "<b>Found bugs? Or want features added!</b><br>"
            'Submit feedback here: Open Help &amp; Info and press the <a href="feedback">Feedback or Problem</a> button.', self)
        bugs.setTextFormat(Qt.TextFormat.RichText)
        bugs.setWordWrap(True)
        bugs.setTextInteractionFlags(Qt.TextInteractionFlag.TextBrowserInteraction)
        bugs.linkActivated.connect(self._open_feedback)
        bugs.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        self.column.addWidget(bugs)
        free = QLabel(f"<b>{APP_TITLE}</b> will always be <b>free!</b> Consider a one-time donation via:", self)
        free.setTextFormat(Qt.TextFormat.RichText)
        free.setWordWrap(True)
        free.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        free.setStyleSheet("font-size: 14px;")
        free.setContentsMargins(0, 8, 0, 0)
        self.column.addWidget(free)
        donation = self.donation_block(with_title=False, scale=0.78, centered=True)  # The words above already say it.
        if donation is not None:
            self.column.addWidget(donation, 0, Qt.AlignmentFlag.AlignHCenter)
        self._stop = QCheckBox("Don't show this again", self)
        self._stop.setStyleSheet(SECONDARY_TEXT_STYLE)
        self.finish(self._stop)  # The tick is in the bottom left corner.

    def _open_feedback(self, _link: str) -> None:
        """The Feedback or Problem link: this window closes, and the program shows its Feedback or Problem button (see `show_feedback`)."""
        self.show_feedback = True
        self.accept()

    @property
    def stop_showing(self) -> bool:
        return self._stop.isChecked()

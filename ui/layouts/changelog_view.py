"""Who helped make a layout, and what each version changed. The Layout Browser's panel shows the contributors as a row of overlapping
GitHub pictures (many of them stack, with a +N at the end), and a Changelog button swaps the panel's details for the list of versions,
the newest at the top. Pressing a picture or a name opens that person's GitHub page."""
from PySide6.QtCore import QRectF, QSize, Qt, QUrl
from PySide6.QtGui import QColor, QDesktopServices, QFont, QIcon, QPainter, QPixmap
from PySide6.QtWidgets import QFrame, QHBoxLayout, QLabel, QPushButton, QScrollArea, QVBoxLayout, QWidget

from services.layouts.layout_catalog_service import CatalogEntry
from ui.constants import SECONDARY_TEXT_STYLE
from ui.layouts.description_view import DescriptionView

STACK_SIZE = 28  # The width of one picture in the row of contributors.
OVERLAP = 10  # How much of a picture the next one covers.
MOST_SHOWN = 5  # More contributors than this stack up behind a +N.
LIST_SIZE = 32


def github_page(login: str) -> QUrl:
    return QUrl(f"https://github.com/{login}")


def circle(login: str, size: int, text: str = "") -> QPixmap:
    """A person's GitHub picture as a circle with a white ring (a grey circle with the first letter, until the picture is fetched).
    `text` replaces the letter (for the +N)."""
    from ui.layouts.layout_browser_page import avatar  # Here, since that page uses this file.

    picture = QPixmap(size, size)
    picture.fill(Qt.GlobalColor.transparent)
    painter = QPainter(picture)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(QColor("#ffffff"))
    painter.drawEllipse(0, 0, size, size)
    inner = size - 4
    found = avatar(login, inner) if login and not text else None
    if found is not None:
        painter.drawPixmap(2, 2, found)
    else:
        painter.setBrush(QColor("#c9ced4"))
        painter.drawEllipse(2, 2, inner, inner)
        painter.setPen(QColor("#4a4f55"))
        font = QFont(painter.font())
        font.setBold(True)
        font.setPixelSize(max(9, inner // 2))
        painter.setFont(font)
        painter.drawText(QRectF(2, 2, inner, inner), Qt.AlignmentFlag.AlignCenter, text or login[:1].upper())
    painter.end()
    return picture


def _picture_button(login: str, size: int, parent: QWidget, words: str) -> QPushButton:
    button = QPushButton(parent)
    button.setFlat(True)
    button.setFixedSize(size, size)
    button.setIconSize(QSize(size, size))
    button.setIcon(QIcon(circle(login, size)))
    button.setCursor(Qt.CursorShape.PointingHandCursor)
    button.setStyleSheet("QPushButton { border: none; background: transparent; padding: 0; } QPushButton:focus { border: 2px solid #1a5fb4; border-radius: %dpx; }" % (size // 2))
    button.setAccessibleName(words)
    button.setAccessibleDescription("Opens their GitHub page in your web browser")
    button.setToolTip(login)
    button.clicked.connect(lambda: QDesktopServices.openUrl(github_page(login)))
    return button


def _versions_words(versions: list[int]) -> str:
    if not versions:
        return "Made the layout"
    return ("Version " if len(versions) == 1 else "Versions ") + ", ".join(str(item) for item in versions)


class ContributorsStrip(QWidget):
    """The pictures of the people who made versions of a layout, overlapping, with the maker first."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._row = QHBoxLayout(self)
        self._row.setContentsMargins(0, 2, 0, 2)
        self._row.setSpacing(-OVERLAP)
        self._logins: list[str] = []
        self.hide()

    def set_entry(self, entry: CatalogEntry) -> None:
        people = entry.contributors()
        while self._row.count():
            item = self._row.takeAt(0)
            if item.widget() is not None:
                item.widget().hide()
                item.widget().deleteLater()
        self._logins = [login for login, _versions in people]
        if len(people) < 2:
            self.hide()  # One person made it: their name is already under the title.
            return
        for login, versions in people[:MOST_SHOWN]:
            self._row.addWidget(_picture_button(login, STACK_SIZE, self, f"{login}, {_versions_words(versions)}"))
        if len(people) > MOST_SHOWN:
            more = QLabel(self)
            more.setFixedSize(STACK_SIZE, STACK_SIZE)
            more.setPixmap(circle("", STACK_SIZE, f"+{len(people) - MOST_SHOWN}"))
            more.setAccessibleName(f"{len(people) - MOST_SHOWN} more contributors. All of them are in the Changelog")
            self._row.addWidget(more)
        self._row.addStretch()
        self.show()

    def refresh(self) -> None:
        """The pictures are drawn again (more of them have been fetched)."""
        for index in range(min(len(self._logins), MOST_SHOWN)):
            widget = self._row.itemAt(index).widget()
            if isinstance(widget, QPushButton):
                widget.setIcon(QIcon(circle(self._logins[index], STACK_SIZE)))


class ChangelogView(QScrollArea):
    """Everyone who has made versions of the layout, then each version from the newest to the first with what changed in it."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWidgetResizable(True)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setAccessibleName("Changelog")
        self._body = QWidget()
        self._column = QVBoxLayout(self._body)
        self._column.setContentsMargins(3, 0, 8, 0)
        self._column.setSpacing(8)
        self.setWidget(self._body)
        self._entry: CatalogEntry | None = None

    def _clear(self, layout) -> None:
        while layout.count():
            item = layout.takeAt(0)
            if item.widget() is not None:
                item.widget().hide()
                item.widget().deleteLater()
            elif item.layout() is not None:
                self._clear(item.layout())

    def set_entry(self, entry: CatalogEntry) -> None:
        self._entry = entry
        self._clear(self._column)
        heading = QLabel("Made by", self._body)
        heading.setStyleSheet("font-weight: bold; font-size: 13px;")
        self._column.addWidget(heading)
        for login, versions in entry.contributors():
            row = QHBoxLayout()
            row.setSpacing(8)
            row.addWidget(_picture_button(login, LIST_SIZE, self._body, f"{login}, {_versions_words(versions)}"))
            name = QPushButton(login, self._body)
            name.setFlat(True)
            name.setCursor(Qt.CursorShape.PointingHandCursor)
            name.setStyleSheet("QPushButton { border: none; color: #1a5fb4; text-align: left; font-weight: bold; padding: 2px; }")
            name.setAccessibleName(f"{login}, GitHub page")
            name.clicked.connect(lambda _checked=False, login=login: QDesktopServices.openUrl(github_page(login)))
            row.addWidget(name)
            words = QLabel(_versions_words(versions) if versions else "The maker of the layout", self._body)
            words.setStyleSheet(SECONDARY_TEXT_STYLE)
            row.addWidget(words)
            row.addStretch()
            self._column.addLayout(row)
        title = QLabel("Changelog", self._body)
        title.setStyleSheet("font-weight: bold; font-size: 13px; margin-top: 8px;")
        self._column.addWidget(title)
        versions = entry.all_versions()  # The newest first.
        for position, info in enumerate(versions):
            who = info.maker or entry.maker
            downloads = entry.version_downloads.get(info.version)
            top = QLabel(
                f"Version {info.version}" + (f"  ·  {info.added}" if info.added else "") + (f"  ·  {who}" if who else "")
                + (f"  ·  {downloads:,} download{'s' if downloads != 1 else ''}" if downloads is not None else ""), self._body)
            top.setStyleSheet("font-weight: bold; margin-top: 6px;")
            self._column.addWidget(top)
            view = DescriptionView(self._body)
            first = position == len(versions) - 1
            view.setText(info.changelog or ("The first version." if first else "No notes."))
            self._column.addWidget(view)
            line = QFrame(self._body)
            line.setFrameShape(QFrame.Shape.HLine)
            line.setStyleSheet("color: #d6dde5;")
            self._column.addWidget(line)
        self._column.addStretch()
        self.verticalScrollBar().setValue(0)

    def refresh(self) -> None:
        """The pictures are drawn again (more of them have been fetched)."""
        if self._entry is not None:
            self.set_entry(self._entry)

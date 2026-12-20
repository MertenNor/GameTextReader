"""My Layouts: the layouts on this computer as rows in a list: a small preview, the name with a line about it under it, the tags, and the
status (an Update tag when a newer version is shared). The layout that was opened last is first, with a green Open now tag. Pressing a
row opens a side panel with what is known about it (the version, the preview, the description, who made it, where it is on GitHub) and what
can be done: Open (the big button), fit it to this screen and go back to how it was, see what changed in a newer version and update to it,
share it, convert one from the previous version, delete it. Double-clicking a row opens it. Files are added here too. The page is the My Layouts
tab of the main window (ui/layouts/layout_tab_pages.py). The work is in services/layouts/layout_library_service.py."""
import html
import os
import threading
import time
from collections.abc import Callable

from PySide6.QtCore import QByteArray, QEasingCurve, QEvent, QFile, QPropertyAnimation, QRect, QSize, QTimer, QUrl, Qt, Signal
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent, QColor, QDesktopServices, QGuiApplication, QIcon, QKeySequence, QPainter, QPixmap, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QDialog,
    QFrame,
    QHBoxLayout,
    QApplication,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QStyle,
    QStyledItemDelegate,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from shiboken6 import isValid

from constants import APP_DOCUMENTS_DIR, DEVELOPER_FULL_NAME, LAYOUTS_REPO, MY_LAYOUTS_DIR
from services.layouts import layout_catalog_service, layout_library_service, layout_service, layout_update_merge_service
from services.layouts.layout_library_service import KIND_OLD, LibraryItem
from ui.layouts.changelog_view import circle
from ui.constants import DANGER_BUTTON_STYLE, ERROR_TEXT_STYLE, SECONDARY_TEXT_STYLE, TABLE_HEADER_STYLE
from ui.widgets.elided_label import ElidedLabel
from ui.help.shortcuts_dialog import ShortcutsDialog
from ui.layouts.fit_layout_dialog import FitLayoutDialog, needs_resizing, this_computer_screens, this_computer_words
from ui.layouts.layout_browser_page import shown_tags, tag_style
from ui.layouts.layout_changes_dialog import LayoutChangesDialog
from ui.layouts.layout_sketch import LayoutSketch
from ui.layouts.update_merge_flow import UpdateFlow

ROW_HEIGHT = 58
PREVIEW_SIZE = (86, 46)  # The small preview in the first column; the column is as wide as the preview and a little room.
OPENED_ROLE = Qt.ItemDataRole.UserRole + 1  # Set on the row of the layout that was opened last.
WARN_ROLE = Qt.ItemDataRole.UserRole + 2  # Set on a row that has something to look at: a yellow line at its left.
WARN_LINE = QColor("#e0a526")
OPENED_LINE = QColor("#2e9e4f")
OPENED_TINT = QColor("#f1f8f2")
ROW_LINE = QColor("#e3e3e3")
OPEN_NOW_CHIP = "background-color: #e3f4e8; color: #1b7a34; border-radius: 9px; padding: 0 7px; font-size: 10px; font-weight: bold;"
NEW_CHIP = "background-color: #e6f0ff; color: #1f4f9e; border-radius: 9px; padding: 0 7px; font-size: 10px; font-weight: bold;"
CRITICAL_CHIP ="background-color: #c62828; color: #ffffff; font-size: 11px; font-weight: bold; border-radius: 4px; padding: 0 6px;"
UPDATE_CHIP ="background-color: #fff4dc; color: #8a5200; border-radius: 9px; padding: 0 7px; font-size: 10px; font-weight: bold;"
AMBER = "color: #b26a00; font-size: 11px; background: transparent;"
GREY = f"{SECONDARY_TEXT_STYLE} font-size: 11px; background: transparent;"
NOTICE_STYLE = "QFrame#layoutNotice { background-color: #fff6d6; border: 1px solid #e0b400; border-radius: 6px; }"
# The GitHub mark (octicon), for the View Submission on GitHub button.
GITHUB_MARK = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 16 16"><path fill="#24292f" d="M8 0C3.58 0 0 3.58 0 8c0 3.54 2.29 6.53 5.47 7.59.4.07.55-.17.55-.38 0-.19-.01-.82-.01-1.49-2.01.37-2.53-.49-2.69-.94-.09-.23-.48-.94-.82-1.13-.28-.15-.68-.52-.01-.53.63-.01 1.08.58 1.23.82.72 1.21 1.87.87 2.33.66.07-.52.28-.87.51-1.07-1.78-.2-3.64-.89-3.64-3.95 0-.87.31-1.59.82-2.15-.08-.2-.36-1.02.08-2.12 0 0 .67-.21 2.2.82.64-.18 1.32-.27 2-.27.68 0 1.36.09 2 .27 1.53-1.04 2.2-.82 2.2-.82.44 1.1.16 1.92.08 2.12.51.56.82 1.27.82 2.15 0 3.07-1.87 3.75-3.65 3.95.29.25.54.73.54 1.48 0 1.07-.01 1.93-.01 2.2 0 .21.15.46.55.38A8.013 8.013 0 0016 8c0-4.42-3.58-8-8-8z"/></svg>"""


def github_icon(size: int = 16) -> QIcon:
    """The GitHub mark as an icon (none when the picture can't be drawn)."""
    try:
        from PySide6.QtSvg import QSvgRenderer

        renderer = QSvgRenderer(QByteArray(GITHUB_MARK.encode("utf-8")))
        picture = QPixmap(size * 2, size * 2)
        picture.fill(Qt.GlobalColor.transparent)
        painter = QPainter(picture)
        renderer.render(painter)
        painter.end()
        return QIcon(picture)
    except (ImportError, RuntimeError):
        return QIcon()


def _version_words(path: str) -> str:
    """"Version 2" for a layout downloaded from the Layout Browser, else ""."""
    origin = layout_catalog_service.origin_of(path)
    return f"Version {origin.get('version', 1)}" if origin else ""


def find_warnings(item: LibraryItem, here: tuple[int, int]) -> list[str]:
    """What there is to look at on this layout, in words (the row has a yellow edge, the panel says them): the screen is another size, no
    program is chosen for its Automations, it is from the previous version."""
    found: list[str] = []
    if item.kind == KIND_OLD:
        return ["Legacy Layout. Convert it to use it."]
    if item.entry is not None and item.entry.screen:
        # A layout made for the screens that this computer has needs no fitting, whether it is one screen or several.
        mine = this_computer_screens()
        fits = not needs_resizing(item.entry.screen, mine)
        spans = int(item.entry.screen.get("screens") or 1)
        words = f"{item.entry.screen['width']} x {item.entry.screen['height']}" + (f", {spans} screens" if spans > 1 else "")
        yours = this_computer_words(mine)
    else:
        fits = item.screen is None or item.screen == here
        words = f"{item.screen[0]} x {item.screen[1]}" if item.screen is not None else ""
        yours = f"{here[0]} x {here[1]}"
    if not fits:
        found.append(f"May need resizing: it was made for {words}, yours is {yours}.")
    if item.watches_without_program:
        found.append("No program is chosen for its Automations.")
    return found


def tags_of(item: LibraryItem) -> list[str]:
    """The tags of a row: what it is for (known for a downloaded layout), how many areas it has, Automations and Text Rules."""
    if item.entry is None:
        return []
    category = str((item.info or {}).get("category") or "")
    return ([category] if category else []) + shown_tags(item.entry)[1:]


LOADING_DOT_SECONDS = 0.2  # How long one look of the loading dots lasts, at least.


class _Note(QLabel):
    """A line that takes no room when it has nothing to say."""

    def setText(self, text: str) -> None:  # noqa: N802
        super().setText(text)
        self.setVisible(bool(text))


class RowDelegate(QStyledItemDelegate):
    """Draws the lines of a row: a thin one under it, a green one at its left edge for the layout that is open (it also has the green
    "Open now" tag in its Status column) and a yellow one for a row that has something to look at (next to the green one when both)."""

    def initStyleOption(self, option, index) -> None:
        super().initStyleOption(option, index)
        option.state &= ~QStyle.StateFlag.State_HasFocus  # No frame around the one cell that has the focus: the whole row is picked.

    def paint(self, painter, option, index) -> None:
        # A faint green wash over the row of the layout that is open (not while the row is picked: its blue shows then).
        if index.sibling(index.row(), 0).data(OPENED_ROLE) and not option.state & QStyle.StateFlag.State_Selected:
            painter.fillRect(option.rect, OPENED_TINT)
        super().paint(painter, option, index)
        # A thin line under each row, so the rows are told apart without a color change under the mouse.
        rect = option.rect
        painter.fillRect(QRect(rect.left(), rect.bottom(), rect.width(), 1), ROW_LINE)
        if index.column() != 0:
            return
        left = rect.left()
        if index.data(OPENED_ROLE):
            painter.fillRect(QRect(left, rect.top(), 4, rect.height()), OPENED_LINE)  # Green: the layout that is open.
            left += 5
        if index.data(WARN_ROLE):
            painter.fillRect(QRect(left, rect.top(), 4, rect.height()), WARN_LINE)


def _dots_icon() -> QIcon:
    """Three dark dots in a row: the small info part of the Open button."""
    picture = QPixmap(36, 36)
    picture.fill(Qt.GlobalColor.transparent)
    painter = QPainter(picture)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(QColor("#111111"))
    for x in (7, 18, 29):
        painter.drawEllipse(QRect(x - 3, 15, 6, 6))
    painter.end()
    return QIcon(picture)


def _transparent(widget: QWidget) -> QWidget:
    """A widget in a cell: the press goes through it to the row."""
    widget.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
    for child in widget.findChildren(QWidget):
        child.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
    return widget


class LayoutDetail(QFrame):
    """The panel with the details of a layout (it comes up when the small info part of the layout's Open button is pressed). It comes up from the bottom of the list (the list stays usable above it). At the left, at the
    top, a small preview and the resizing tag (words, and on a second line Fix, or "Resizing fixed" and Change). Next to it the name, all the
    way across up to the buttons, with the version under it; under them the description, as wide as there is room, and at its right (down,
    next to the buttons) who made it. View Submission on GitHub and Share under all that. In a column at the far right: Close at the top, and in the middle of the
    height, when there is an update, "Update to Version N", the Update button and What Changed. Opening the layout is done in the list."""

    share_requested = Signal(str)
    update_requested = Signal(str)
    convert_requested = Signal(str)
    fit_requested = Signal(str)
    changes_requested = Signal(str)
    delete_requested = Signal(str)
    rename_requested = Signal(str)
    duplicate_requested = Signal(str)
    cancelled = Signal()

    MOST_HEIGHT = 300  # How tall the panel gets, at most.
    RIGHT_WIDTH = 160  # How wide the buttons at the far right are.

    def __init__(self, parent: QWidget) -> None:
        super().__init__(parent)
        self.setObjectName("layoutDetail")
        self.setStyleSheet("QFrame#layoutDetail { background-color: #f5f7f9; border-top: 1px solid #b9c7d6; }")
        self._path = ""
        outer = QHBoxLayout(self)
        outer.setContentsMargins(14, 10, 14, 10)
        outer.setSpacing(12)
        self._content, self._right = QVBoxLayout(), QVBoxLayout()
        self._content.setSpacing(4)
        self._right.setSpacing(6)
        outer.addLayout(self._content, 1)
        outer.addLayout(self._right, 0)
        self.setMaximumHeight(0)
        self._animation = QPropertyAnimation(self, b"maximumHeight", self)
        self._animation.setDuration(180)
        self._animation.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._animation.finished.connect(self._after_slide)
        self._closing = False
        self.hide()

    def eventFilter(self, watched, event) -> bool:  # noqa: N802
        """The name in the panel: a double-click or a right-click (or the Menu key) on it asks for a new name."""
        kind = event.type()
        if (kind == QEvent.Type.MouseButtonDblClick and event.button() == Qt.MouseButton.LeftButton) or kind == QEvent.Type.ContextMenu:
            QTimer.singleShot(0, lambda path=self._path: self.rename_requested.emit(path))  # Later: renaming redraws the panel.
            return True
        return super().eventFilter(watched, event)

    # -- coming up from the bottom, and going down again -----------------------------------------------------

    def _slide_to(self, height: int) -> None:
        self._animation.stop()
        self._animation.setStartValue(self.maximumHeight() if self.isVisible() else 0)
        self._animation.setEndValue(height)
        self._animation.start()

    def open_panel(self) -> None:
        """Comes up (or, when it is up, changes to the height the new content needs)."""
        self._closing = False
        self.show()
        self.layout().activate()
        needed = max(self.sizeHint().height(), self.minimumSizeHint().height(), self.layout().minimumSize().height())
        self._slide_to(min(max(needed + 6, 230), self.MOST_HEIGHT))

    def close_panel(self) -> None:
        """Goes down and is hidden."""
        if not self.isVisible():
            return
        self._closing = True
        self._slide_to(0)

    def _after_slide(self) -> None:
        if self._closing:
            self.hide()

    @staticmethod
    def _clear(layout) -> None:
        """Empties a layout, and the rows inside it, hiding what was in them at once (so nothing is left drawn)."""
        while layout.count():
            old = layout.takeAt(0)
            widget = old.widget()
            if widget is not None:
                widget.hide()
                widget.setParent(None)
                widget.deleteLater()
            elif old.layout() is not None:
                LayoutDetail._clear(old.layout())

    def show_item(
        self, item: LibraryItem, here: tuple[int, int], is_open: bool, update: tuple[int, object] | None, has_original: bool,
    ) -> None:
        """Fills the panel for a layout. update: (the version you have, the entry of the newest) when a newer one is shared. has_original:
        the layout was fitted to this screen (so it says "Resizing fixed")."""
        self._path = item.path
        self._clear(self._content)
        self._clear(self._right)
        info = item.info or {}
        caption_style = "font-size: 10px; font-weight: bold; color: #5d6671; background: transparent;"

        def text(words: str, style: str = "") -> QLabel:
            label = QLabel(words, self)
            label.setWordWrap(True)
            label.setStyleSheet(style or "background: transparent;")
            return label

        def caption(words: str, extra: str = "") -> QLabel:
            label = QLabel(words.upper(), self)
            label.setStyleSheet(caption_style + extra)
            label.setAccessibleName(words)
            return label

        def button(words: str, signal: Signal, description: str = "") -> QPushButton:
            made = QPushButton(words, self)
            if description:
                made.setAccessibleDescription(description)
            made.clicked.connect(lambda: signal.emit(item.path))
            return made

        warnings = find_warnings(item, here)
        resize = next((line for line in warnings if line.startswith("May need resizing")), "")
        other_warnings = [line for line in warnings if line != resize]

        body = QHBoxLayout()
        body.setSpacing(18)
        # Left: the small preview, and under it the resizing tag: a line of words, and under it the Fix button (or, once it is fitted,
        # "Resizing fixed" in green and a Change button).
        left = QVBoxLayout()
        left.setSpacing(6)
        if item.entry is not None:
            sketch = LayoutSketch(84, self)
            sketch.setFixedWidth(150)
            sketch.set_layout(item.entry.screen, [area.region for area in item.entry.areas], item.entry.detections)
            screen_w, screen_h = sketch._screen
            sketch.setFixedHeight(min(84, round(142 * screen_h / screen_w) + 8))  # As tall as the picture, so the words come right under it.
            left.addWidget(sketch, 0, Qt.AlignmentFlag.AlignTop)
        if item.kind != KIND_OLD and (resize or has_original):
            fixed = not resize
            tag = QWidget(self)
            tag_column = QVBoxLayout(tag)
            tag_column.setContentsMargins(0, 2, 0, 0)
            tag_column.setSpacing(3)
            words = QLabel("Resizing fixed" if fixed else "May need resizing", tag)
            words.setAlignment(Qt.AlignmentFlag.AlignHCenter)
            words.setStyleSheet(f"background: transparent; font-weight: bold; color: {'#1b7a34' if fixed else '#8a5200'};")
            words.setAccessibleName(words.text())
            if resize:
                tag.setToolTip(resize)
                words.setAccessibleDescription(resize)
            tag_column.addWidget(words, 0, Qt.AlignmentFlag.AlignHCenter)
            act = QPushButton("Change" if fixed else "Fix", tag)
            act.setAccessibleName("Change how it is fitted" if fixed else "Fix the size")
            act.setAccessibleDescription(
                "Opens the window where you pick how the boxes of this layout are fitted to your screen. It can also take the layout back to how it was")
            act.clicked.connect(lambda: self.fit_requested.emit(item.path))
            colors = ("#5bb97a", "#2f9a57", "#0e3a1d", "#6cc989") if fixed else ("#e0a526", "#c98f14", "#3a2500", "#eab540")
            act.setStyleSheet(
                f"QPushButton {{ background-color: {colors[0]}; border: 1px solid {colors[1]}; border-radius: 3px; padding: 1px 12px; "
                f"color: {colors[2]}; font-weight: bold; }} QPushButton:hover {{ background-color: {colors[3]}; }}"
            )
            tag_column.addWidget(act, 0, Qt.AlignmentFlag.AlignHCenter)
            tag.setSizePolicy(QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Maximum)
            left.addWidget(tag, 0, Qt.AlignmentFlag.AlignTop)
        elif resize:
            left.addWidget(text(resize, AMBER))
        left.addStretch()
        left_box = QWidget(self)
        left_box.setFixedWidth(150)
        left_box.setLayout(left)
        left.setContentsMargins(0, 0, 0, 0)
        body.addWidget(left_box)

        # Middle: the description.
        # Middle: the name (all the way across, up to the buttons) with the version under it, and under them the description with the tags and
        # who made it at its right.
        middle = QVBoxLayout()
        middle.setSpacing(2)
        title = text(item.name, "font-size: 19px; font-weight: bold; background: transparent;")
        title.setAccessibleName(item.name)
        title.setToolTip("Double-click or right-click to rename")
        title.installEventFilter(self)  # Double-click and right-click rename (see eventFilter).
        middle.addWidget(title)
        version = _version_words(item.path)
        if version:
            middle.addWidget(text(version, GREY))
        desc_col = QVBoxLayout()
        desc_col.setSpacing(2)
        description = str(info.get("description") or "")
        if description:
            from services.layouts import description_markup

            desc_col.addWidget(caption("Description", "margin-top: 6px;"))
            scroll = QScrollArea(self)
            scroll.setFrameShape(QFrame.Shape.NoFrame)
            scroll.setWidgetResizable(True)
            scroll.setMaximumHeight(90)
            scroll.setAccessibleName("Description")
            words = QLabel(description_markup.plain(description), scroll)
            words.setWordWrap(True)
            words.setStyleSheet("background: transparent;")
            words.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft)
            scroll.setWidget(words)
            scroll.setStyleSheet("QScrollArea { background: transparent; }")
            desc_col.addWidget(scroll)
        desc_col.addStretch()

        # Right of that, a narrower part: the tags on two lines, and under them who made it.
        side = QVBoxLayout()
        side.setSpacing(2)
        people = info.get("people") if isinstance(info.get("people"), list) else []
        if people or item.folder != "Downloaded":
            side.addWidget(caption("Made by", "margin-top: 6px;"))
            users = QHBoxLayout()
            users.setSpacing(10)
            if people:
                for entry in people:
                    login = str(entry[0]) if isinstance(entry, (list, tuple)) and entry else ""
                    if not login:
                        continue
                    one = QHBoxLayout()
                    one.setSpacing(4)
                    picture = QLabel(self)
                    picture.setPixmap(circle(login, 22))
                    picture.setAccessibleName("")
                    one.addWidget(picture)
                    name = QLabel(f'<a href="https://github.com/{login}" style="color: #1a5fb4;">{login}</a>', self)
                    name.setTextFormat(Qt.TextFormat.RichText)
                    name.setOpenExternalLinks(True)
                    name.setTextInteractionFlags(Qt.TextInteractionFlag.LinksAccessibleByMouse | Qt.TextInteractionFlag.LinksAccessibleByKeyboard)
                    one.addWidget(name)
                    users.addLayout(one)
            else:
                users.addWidget(QLabel("<b>You</b>", self))
            users.addStretch()
            side.addLayout(users)
        side.addStretch()
        side_box = QWidget(self)
        side_box.setFixedWidth(140)  # Just room for a name and its picture: the rest is for the description.
        side.setContentsMargins(0, 0, 0, 0)
        side_box.setLayout(side)
        desc_row = QHBoxLayout()
        desc_row.setSpacing(8)
        desc_row.addLayout(desc_col, 1)
        desc_row.addWidget(side_box, 0, Qt.AlignmentFlag.AlignVCenter)  # At the right, next to the buttons, in the middle of the height (its text starts at its left).
        middle.addLayout(desc_row, 1)
        body.addLayout(middle, 1)
        self._content.addLayout(body)

        for line in other_warnings:
            self._content.addWidget(text(line, AMBER))
        if item.program:
            self._content.addWidget(text(f"This layout starts automations monitoring when you open <b>{html.escape(item.program)}</b>.", GREY))

        # Under all that: where it is on GitHub (to read about it, comment, and follow it there), and for your own layouts, sharing it.
        extras = QHBoxLayout()
        issue = int(info.get("issue") or 0)
        if issue:
            source = QPushButton("View Submission on GitHub", self)
            source.setIcon(github_icon(16))
            source.setAccessibleName("View Submission on GitHub")
            source.setAccessibleDescription("Opens this layout's page on GitHub, in your web browser, to read about it and comment")
            source.clicked.connect(lambda: QDesktopServices.openUrl(QUrl(f"https://github.com/{LAYOUTS_REPO}/issues/{issue}")))
            extras.addWidget(source)
        if item.kind != KIND_OLD and item.folder != "Downloaded":
            extras.addWidget(button(
                "Share This Layout...", self.share_requested,
                "Sends this layout in to be shared with others in the Layout Browser. Needs a GitHub account"))
        extras.addStretch()
        if extras.count() > 1:
            self._content.addLayout(extras)
        self._content.addStretch()

        # The column at the far right: Close at the top; in the middle of the height, when there is an update, the words
        # "Update to Version N", the Update button and What Changed under it.
        close = QPushButton("Close", self)
        close.setAccessibleDescription("Close the details of this layout")
        close.clicked.connect(self.cancelled)
        close_row = QHBoxLayout()
        close_row.addStretch()
        close_row.addWidget(close)
        self._right.addLayout(close_row)
        self._right.addStretch(1)
        self.primary = close
        under = QVBoxLayout()
        under.setSpacing(3)
        under.setContentsMargins(0, 0, 0, 0)
        record = layout_catalog_service.go_back(update[1], update[0]) if update is not None else None
        merging = update is not None and layout_update_merge_service.will_merge(item.path, update[1])  # You changed it: the button says Merge.
        if record is not None and item.kind != KIND_OLD:
            # The version they have was withdrawn: why, and a button to the one that is shared.
            color = "#c62828" if record["critical"] else "#8a5200"
            title = QLabel(layout_catalog_service.go_back_heading(record, update[0]), self)
            title.setWordWrap(True)
            title.setFixedWidth(self.RIGHT_WIDTH)
            title.setAlignment(Qt.AlignmentFlag.AlignHCenter)
            title.setStyleSheet(f"background: transparent; color: {color}; font-weight: bold;")
            under.addWidget(title)
            why = QLabel(f"Reason:\n{record['reason']}", self)
            why.setTextFormat(Qt.TextFormat.PlainText)
            why.setWordWrap(True)
            why.setFixedWidth(self.RIGHT_WIDTH)
            why.setStyleSheet(
                "background-color: #fdecea; color: #7a1010; border: 1px solid #c62828; border-radius: 5px; padding: 5px 7px; font-size: 11px;"
                if record["critical"] else
                "background-color: #fff4dc; color: #5c3a00; border: 1px solid #e0a526; border-radius: 5px; padding: 5px 7px; font-size: 11px;")
            under.addWidget(why)
            get = QPushButton(f"Merge with Version {update[1].version}..." if merging else f"Replace with Version {update[1].version}", self)
            get.setAccessibleDescription(
                f"{layout_catalog_service.go_back_heading(record, update[0])}. Reason: {record['reason']} "
                + ("Asks what to keep from your changes and from the older version" if merging else
                   "Downloads the older version over this layout. Changes you made to this file are replaced"))
            get.setMinimumSize(self.RIGHT_WIDTH, 30)
            get.clicked.connect(lambda: self.update_requested.emit(item.path))
            under.addWidget(get)
        elif update is not None and item.kind != KIND_OLD:
            version_words = QLabel(f"Update to Version {update[1].version}", self)
            version_words.setAlignment(Qt.AlignmentFlag.AlignHCenter)
            version_words.setStyleSheet("background: transparent; color: #8a5200; font-weight: bold;")
            under.addWidget(version_words)
            get = QPushButton(f"Merge with Version {update[1].version}..." if merging else "Update", self)
            get.setAccessibleName(f"{'Merge with' if merging else 'Update to'} Version {update[1].version}")
            get.setAccessibleDescription(
                f"You have version {update[0]}. Asks what to keep from your changes and from the newer version" if merging else
                f"You have version {update[0]}. Downloads the newer version over this layout. Changes you made to this file are replaced")
            get.setMinimumSize(self.RIGHT_WIDTH, 30)
            get.setStyleSheet(
                "QPushButton { background-color: #e0a526; border: 1px solid #c98f14; border-radius: 5px; padding: 3px 8px; "
                "color: #3a2500; font-weight: bold; } QPushButton:hover { background-color: #eab540; }"
            )
            get.clicked.connect(lambda: self.update_requested.emit(item.path))
            under.addWidget(get)
            under.addWidget(button("What Changed...", self.changes_requested, "Shows the old version and the new one side by side, with what was added or removed"))
        self._right.addLayout(under)
        self._right.addStretch(1)
        delete = QPushButton("Delete...", self)
        delete.setAccessibleName(f"Delete {item.name}")
        delete.setAccessibleDescription("Asks first, then moves this layout to the recycle bin")
        delete.clicked.connect(lambda: self.delete_requested.emit(item.path))
        delete_row = QHBoxLayout()
        delete_row.addStretch()
        for words, signal, about in (
            ("Rename...", self.rename_requested, "Give this layout another name"),
            ("Duplicate", self.duplicate_requested, "Make a copy in My Layouts that you can change. No update replaces it"),
        ):
            other = QPushButton(words, self)
            other.setAccessibleDescription(about)
            other.clicked.connect(lambda _checked=False, signal=signal: signal.emit(item.path))
            delete_row.addWidget(other)
        delete_row.addWidget(delete)
        self._right.addLayout(delete_row)
        self.open_panel()


class MyLayoutsPage(QWidget):
    """Pick a layout to open: `layout_chosen` is sent with its path. It is opened like any layout, with the question about the screen
    size when it was made for another one."""

    layout_chosen = Signal(str)
    merge_ready = Signal(object)  # A merge was picked: the program opens it, unsaved (a PendingMerge).
    layout_renamed = Signal(str, str)  # The old path and the new one.
    updates_found = Signal(list)  # The names of the layouts that have a newer version (after the person checked).
    _listed = Signal(object)
    new_requested = Signal()  # New Layout was pressed: the program makes it.

    def __init__(
        self, parent: QWidget | None, current_path: Callable[[], str | None], search: QLineEdit, last_layout: Callable[[], str] | None = None,
        hotkey_service=None,
    ) -> None:
        """search: the search box of the page (it filters the layouts of this page).
        last_layout: gives the path of the layout used last: it is first in the list when no layout is open."""
        super().__init__(parent)
        self._current_path = current_path
        self._hotkey_service = hotkey_service  # Listens for the key pressed to be written into a description (in the Share window).
        self._last_layout = last_layout or (lambda: "")
        self._items: list[LibraryItem] = []
        self._rows: list[LibraryItem] = []  # The layouts that are listed now, in the order of the list.
        self._panel_open = False  # The details are up only after the dots of a row's button were pressed.
        self._sort_column = 1  # The list is sorted by this column of the header (1: Name, 2: Tags, 3: Status) ...
        self._sort_reverse = False  # ... this way round.
        self._delete_mode = False  # Delete... was pressed: the layouts to delete are ticked in the list (like on the Read Areas tab).
        self._delete_ticked: set[str] = set()  # The paths of the layouts that are ticked for deleting.
        self._name_labels: dict[str, QLabel] = {}  # The name in each row, by the layout's path (a line goes through the ticked ones).
        self._updates: dict = {}
        self._picked: str = ""
        self._want_update = False  # Show Me was pressed: the first layout with an update is opened once the tiles are there.
        self._asked: set[str] = set()  # The strays in Downloaded that were asked about since the window opened.
        self._listed.connect(self._on_listed)
        self._refresh_pressed = 0.0  # When Refresh was pressed (0: it was not, the list is not blank).
        self._update_flow = UpdateFlow(self)
        self._update_flow.finished.connect(self._on_update_done)
        self._update_flow.cancelled.connect(self._on_update_cancelled)
        self._update_flow.merge_ready.connect(self._on_merge_ready)

        outer = QVBoxLayout(self)
        outer.setContentsMargins(16, 12, 16, 12)
        left = QVBoxLayout()
        self._search = search
        self._search.textChanged.connect(self._apply_search)
        # The buttons of this page: the window puts them at the right of the search box.
        self.toolbar = QWidget(self)
        top = QHBoxLayout(self.toolbar)
        top.setContentsMargins(0, 0, 0, 0)
        self._new_button = QPushButton("New Layout", self.toolbar)
        self._new_button.setAccessibleDescription("Makes an empty layout in My Layouts and opens it")
        self._new_button.clicked.connect(self.new_requested)
        top.addWidget(self._new_button)
        self._folder_button = QPushButton("Open Layouts Folder", self.toolbar)
        self._folder_button.setAccessibleDescription("Opens the folder where your layouts are kept, in your file explorer")
        self._folder_button.clicked.connect(self._on_open_folder)
        top.addWidget(self._folder_button)
        self._refresh = QPushButton("Refresh Layouts", self.toolbar)
        self._refresh.setAccessibleDescription("Looks in the Layouts folder again, for layouts that were added or removed outside the program")
        self._refresh.setToolTip("Look in the Layouts folder again")
        self._refresh.clicked.connect(self._on_refresh)
        top.addWidget(self._refresh)

        # At the far right of the top row: Delete... (the same way as on the Read Areas tab: tick the layouts to delete, then Delete Selected).
        self.far_controls = QWidget(self)
        far = QHBoxLayout(self.far_controls)
        far.setContentsMargins(0, 0, 0, 0)
        far.setSpacing(8)
        self._cancel_delete = QPushButton("Cancel", self.far_controls)
        self._cancel_delete.setAccessibleDescription("Stop picking layouts to delete, without deleting any")
        self._cancel_delete.clicked.connect(self._exit_delete_mode)
        self._cancel_delete.hide()
        far.addWidget(self._cancel_delete)
        self._delete_button = QPushButton("Delete...", self.far_controls)
        self._delete_button.setAccessibleDescription(
            "Pick layouts in the list to delete them. Tick the ones to delete, then press this again. They go to the recycle bin")
        self._delete_button.clicked.connect(self._on_delete_clicked)
        far.addWidget(self._delete_button)

        # Layouts found where earlier builds kept them: nothing is moved unless the person says so.
        self._old_notice = QFrame(self)
        self._old_notice.setObjectName("layoutNotice")
        self._old_notice.setStyleSheet(NOTICE_STYLE)
        notice = QHBoxLayout(self._old_notice)
        self._old_label = QLabel("", self._old_notice)
        self._old_label.setWordWrap(True)
        self._old_label.setStyleSheet("background: transparent;")
        notice.addWidget(self._old_label, 1)
        old_open = QPushButton("Open the Folder", self._old_notice)
        old_open.setAccessibleDescription("Opens the folder where those layouts are, in your file explorer")
        old_open.clicked.connect(lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(APP_DOCUMENTS_DIR)))
        notice.addWidget(old_open)
        self._old_move = QPushButton("Move Them Here...", self._old_notice)
        self._old_move.setAccessibleDescription("Moves them into the Layouts folder, after asking")
        self._old_move.clicked.connect(self._on_move_old)
        notice.addWidget(self._old_move)
        self._old_notice.hide()
        left.addWidget(self._old_notice)

        self._message = _Note("Looking for your layouts...", self)
        self._message.setStyleSheet(SECONDARY_TEXT_STYLE)
        self._message.setWordWrap(True)
        left.addWidget(self._message)

        # The list: a row for each layout (a small preview, the name with a line under it, the tags, the status). The header sorts it.
        self._table = QTableWidget(0, 6, self)
        self._table.setAccessibleName("Your layouts")
        self._table.setHorizontalHeaderLabels(["Layout", "Name", "Last Used", "Status", "", "Delete"])
        self._table.setFrameShape(QFrame.Shape.NoFrame)
        self._table.verticalHeader().hide()
        self._table.verticalHeader().setDefaultSectionSize(ROW_HEIGHT)
        self._table.setShowGrid(False)
        self._table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self._table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self._table.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self._table.setItemDelegate(RowDelegate(self._table))
        self._table.setTabKeyNavigation(False)  # Tab leaves the list (arrow keys move inside it); otherwise it walks every cell, and never gets out.
        header = self._table.horizontalHeader()
        header.setStyleSheet(TABLE_HEADER_STYLE)
        header.setStretchLastSection(False)
        header.setSectionsClickable(True)
        header.setSortIndicatorShown(True)
        header.setSortIndicator(1, Qt.SortOrder.AscendingOrder)
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Fixed)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.Fixed)
        header.setSectionResizeMode(3, QHeaderView.ResizeMode.Fixed)
        header.setSectionResizeMode(4, QHeaderView.ResizeMode.Fixed)
        header.setSectionResizeMode(5, QHeaderView.ResizeMode.Fixed)
        self._table.setColumnWidth(0, PREVIEW_SIZE[0] + 18)
        self._table.setColumnWidth(2, 130)
        self._table.setColumnWidth(3, 80)
        self._table.setColumnWidth(4, 150)
        self._table.setColumnWidth(5, 70)
        self._table.setColumnHidden(5, True)
        # The picked row is all light blue (the names and tags in it stay easy to read), with no frame on one cell.
        self._table.setStyleSheet(
            "QTableWidget { background-color: #ffffff; outline: 0; }"
            "QTableWidget::item:selected { background-color: #dbe8f7; color: #000000; border: none; }"
            "QTableWidget::item:selected:!active { background-color: #dbe8f7; color: #000000; }"
            "QTableWidget::item:focus { border: none; outline: 0; }"
        )
        header.sectionClicked.connect(self._on_header)
        self._table.itemSelectionChanged.connect(self._on_row_selected)
        self._share_window = None  # The window for sending a layout in, once it has been opened.
        self._table.cellDoubleClicked.connect(self._on_row_double_click)
        for key, act in ((Qt.Key.Key_F2, self._on_rename), (Qt.Key.Key_Delete, self._on_delete_one)):
            shortcut = QShortcut(QKeySequence(key), self._table)
            shortcut.setContext(Qt.ShortcutContext.WidgetShortcut)  # Only with the list in focus, not while typing elsewhere.
            shortcut.activated.connect(lambda act=act: self._on_row_key(act))
        self._search.returnPressed.connect(self._open_first_match)
        self._table.cellClicked.connect(self._on_cell_clicked)
        # A right click (or the menu key) on a layout slides up its details, the same as the three dots of its button.
        self._table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self._table.customContextMenuRequested.connect(self._on_row_right_click)
        # The keyboard way to the details (the three dots of the row's button): the Menu key, or Shift+F10.
        for combo in (QKeySequence(Qt.Key.Key_Menu), QKeySequence("Shift+F10")):
            QShortcut(combo, self._table, activated=lambda: self._toggle_info_of_row(self._table.currentRow()),
                      context=Qt.ShortcutContext.WidgetShortcut)
        self._table.setAccessibleDescription(
            "Arrow keys pick a layout. Enter opens it, F2 renames it, Delete deletes it after asking. The Menu key, or Shift and F10, shows or hides its details. Tab leaves the list")
        for key in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            QShortcut(QKeySequence(key), self._table, activated=self._on_row_enter, context=Qt.ShortcutContext.WidgetShortcut)
        left.addWidget(self._table, 1)
        self._detail = LayoutDetail(self)  # Comes up from the bottom of the list.
        left.addWidget(self._detail)

        # Under the list: who made the program, and at the right the keys for moving around.
        footer = QHBoxLayout()
        developer = QLabel(f"Developed by: {DEVELOPER_FULL_NAME}, using Claude Code", self)
        developer.setStyleSheet("color: #555555; font-size: 11px;")
        footer.addWidget(developer)
        footer.addStretch()
        shortcuts = QPushButton("No Mouse? Use These Keys", self)
        shortcuts.setAccessibleDescription("The keys that work inside the window: moving between areas and tabs, and in lists")
        shortcuts.clicked.connect(lambda: ShortcutsDialog(self.window()).exec())
        footer.addWidget(shortcuts)
        left.addLayout(footer)

        outer.addLayout(left, 1)

        self._detail.share_requested.connect(self._on_share)
        self._detail.update_requested.connect(self._on_update)
        self._detail.convert_requested.connect(self._on_convert)
        self._detail.fit_requested.connect(self._on_fit)
        self._detail.changes_requested.connect(self._on_changes)
        self._detail.cancelled.connect(self._on_cancel)
        self._detail.delete_requested.connect(self._on_delete_one)
        self._detail.rename_requested.connect(self._on_rename)
        self._detail.duplicate_requested.connect(self._on_duplicate)
        self.focus_widget = self._search

    @staticmethod
    def _here() -> tuple[int, int]:
        size = QGuiApplication.primaryScreen().geometry().size()
        return size.width(), size.height()

    # -- looking for the layouts -------------------------------------------------------------------

    def showEvent(self, event) -> None:
        super().showEvent(event)
        self.reload()

    def reload(self) -> None:
        self._message.setText("Looking for your layouts...")
        self._message.setStyleSheet(SECONDARY_TEXT_STYLE)

        def work() -> None:
            layout_library_service.make_folders()
            items = layout_library_service.list_layouts(layout_library_service.folders_to_look_in())
            self._listed.emit((items, layout_library_service.old_places_count()))

        threading.Thread(target=work, daemon=True).start()

    def set_updates(self, found: dict) -> None:
        """The downloaded layouts that have a newer version, by the key of their path (from the check for updates)."""
        self._updates = found
        self._fill_table()

    def show_new(self, path: str) -> None:
        """A layout that was just made: listed, and picked. A search that would hide it is cleared."""
        self._search.clear()
        self._picked = path
        self.reload()

    def say(self, note: str) -> None:
        """Tells a screen reader what was just done. Nothing is written on the page: the list shows it."""
        if note:
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, note))

    def show_loading(self, path: str) -> Callable[[], None]:
        """Dots in the Status column of a layout that is being opened. Returns what the loading calls between its parts: loading holds
        the window up, so no timer runs, and each call moves the dots on (when it is time) and paints them at once."""
        row = next((index for index, item in enumerate(self._rows) if item.path == path), None)
        if row is None:
            return lambda: None
        box = QWidget()
        line = QHBoxLayout(box)
        line.setContentsMargins(4, 0, 4, 0)
        dots = QLabel(".", box)
        dots.setStyleSheet("font-size: 18px; font-weight: bold; color: #1f4f9e; background: transparent;")
        line.addWidget(dots, 0, Qt.AlignmentFlag.AlignVCenter)
        line.addStretch()
        self._table.setCellWidget(row, 3, _transparent(box))
        moved = time.monotonic()

        def step() -> None:
            nonlocal moved
            if isValid(dots) and time.monotonic() - moved >= LOADING_DOT_SECONDS:
                moved = time.monotonic()
                dots.setText(". . ."[:1 if len(dots.text()) >= 5 else len(dots.text()) + 2])
                dots.repaint()  # Painted now, without letting anything else run while the layout is half loaded.

        return step

    def hide_loading(self) -> None:
        """The list as it was: the layout was not opened."""
        self._fill_table()

    def show_first_update(self) -> None:
        """Opens the side panel of the first layout that has a newer version (what "Show Me" in the Add-ons tab leads to). When the
        layouts are not listed yet, it is done as soon as they are."""
        self._want_update = True
        self._pick_update()

    def _pick_update(self) -> None:
        for item in self._rows:
            if layout_catalog_service.origin_key(item.path) in self._updates:
                self._want_update = False
                self._on_info(item.path)
                return

    def _on_refresh(self) -> None:
        """The Refresh button: the list goes blank and is read again, so the press is seen to do something even when nothing in the
        Layouts folder has changed."""
        self._table.setRowCount(0)
        self._refresh_pressed = time.monotonic()
        self.reload()

    def _on_listed(self, result: tuple[list[LibraryItem], int]) -> None:
        if self._refresh_pressed:
            wait = max(0, 250 - int((time.monotonic() - self._refresh_pressed) * 1000))  # The blank list shows at least a moment.
            self._refresh_pressed = 0.0
            if wait:
                QTimer.singleShot(wait, lambda: self._apply_listed(result))
                return
        self._apply_listed(result)

    def _apply_listed(self, result: tuple[list[LibraryItem], int]) -> None:
        self._items, old_count = result
        self._fill_table()
        if old_count:
            self._old_label.setText(
                f"{old_count} layout{'s were' if old_count != 1 else ' was'} found outside the Layouts folder, in the place earlier versions "
                "used. They are not listed here until they are moved. Nothing is moved unless you press Move Them Here."
            )
            self._old_notice.show()
        else:
            self._old_notice.hide()
        QTimer.singleShot(0, self._ask_about_strays)

    def _ask_about_strays(self) -> None:
        """Layouts in Downloaded that did not come from the Layout Browser never get updates: asks whether to move them to My Layouts.
        Leave It is remembered, so they are not asked about again."""
        strays = [item for item in layout_library_service.not_from_browser(self._items) if item.path not in self._asked]
        if not strays:
            return
        self._asked.update(item.path for item in strays)
        box = QMessageBox(self)
        box.setWindowTitle("Not From the Layout Browser")
        box.setIcon(QMessageBox.Icon.Question)
        if len(strays) == 1:
            box.setText(f"{strays[0].name} is in Downloaded, but it was not downloaded from the Layout Browser, so it won't get updates.")
        else:
            box.setText(f"{len(strays)} layouts are in Downloaded, but they were not downloaded from the Layout Browser, so they won't get updates.")
            box.setDetailedText("\n".join(item.name for item in strays))
        box.setInformativeText("Move " + ("it" if len(strays) == 1 else "them") + " to My Layouts?")
        move = box.addButton("Move to My Layouts", QMessageBox.ButtonRole.AcceptRole)
        leave = box.addButton("Leave It", QMessageBox.ButtonRole.RejectRole)
        box.setDefaultButton(move)
        box.exec()
        if box.clickedButton() is move:
            try:
                for item in strays:
                    layout_library_service.move_layout(item.path, layout_library_service.MY_LAYOUTS_FOLDER)
            except OSError as error:
                QMessageBox.critical(self, "Move Layout", f"Couldn't move it:\n{error}")
            self._search.setFocus()
            self.reload()
        elif box.clickedButton() is leave:
            layout_library_service.leave_alone([item.path for item in strays])

    def _on_move_old(self) -> None:
        count = layout_library_service.old_places_count()
        answer = QMessageBox.question(
            self, "Move Layouts",
            f"Move {count} layout{'s' if count != 1 else ''} into the Layouts folder?\n\n"
            "Layouts loose in the data folder go into My Layouts, and the ones in the old downloads folder go into Downloaded. "
            "What was kept about them (where they were downloaded from, how they were before fitting, and drafts of layouts being sent in) "
            "goes along. Nothing is deleted.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        moved, problems = layout_library_service.move_from_old_places()
        if problems:
            QMessageBox.warning(self, "Move Layouts", "Some could not be moved:\n" + "\n".join(problems))
        self._search.setFocus()  # The notice goes away: the focus is put where it stays.
        self.reload()

    # -- the list ------------------------------------------------------------------------------------

    def _opened_path(self) -> str:
        """The layout that is open now, else the one that was opened last: it is first in the list, with a green line under it."""
        path = self._current_path() or self._last_layout()
        return os.path.normcase(os.path.abspath(path)) if path else ""

    def _search_text(self, item: LibraryItem) -> str:
        info = item.info or {}
        people = [str(entry[0]) for entry in info.get("people") or [] if isinstance(entry, (list, tuple)) and entry]
        return " ".join([item.name, item.program, str(info.get("short") or ""), str(info.get("description") or ""), *tags_of(item), *people]).lower()

    def _sort_key(self, item: LibraryItem):
        if self._sort_column == 2:
            return item.last_used
        if self._sort_column == 3:
            return 0 if layout_catalog_service.origin_key(item.path) in self._updates else 1
        return item.name.lower()

    def _fill_table(self) -> None:
        """Draws the list again: the layouts that match the search, in the order the header says, the opened one first."""
        words = self._search.text().lower().split()
        opened = self._opened_path()

        def key_of(item: LibraryItem) -> str:
            return os.path.normcase(os.path.abspath(item.path))

        # A button of a row that has the focus is about to be replaced: the focus is put on the list, so it never falls to the sidebar
        # (which would switch the page).
        focus = QApplication.focusWidget()
        if focus is not None and self._table.isAncestorOf(focus):
            self._table.setFocus()
        self._name_labels = {}
        rows = [item for item in self._items if all(word in self._search_text(item) for word in words)]
        rows.sort(key=self._sort_key, reverse=self._sort_reverse)
        rows.sort(key=lambda item: key_of(item) != opened)  # The opened one first (the sort keeps the rest as they were).
        self._rows = rows
        here = self._here()
        table = self._table
        table.blockSignals(True)
        table.clearContents()
        table.setRowCount(len(rows))
        for row, item in enumerate(rows):
            update = self._updates.get(layout_catalog_service.origin_key(item.path))
            warnings = find_warnings(item, here)
            is_opened = key_of(item) == opened
            tags = tags_of(item)
            version = f"Version {item.info['version']}" if (item.info or {}).get("version") else ""
            spoken = f"{item.name}. " + (version + ". " if version else "")
            spoken += ("Tags: " + ", ".join(tags) + ". " if tags else "") + (f"Last used {item.last_used}. " if item.last_used else "New, never opened. ")
            record = layout_catalog_service.go_back(update[1], update[0]) if update else None
            news = f"{layout_catalog_service.go_back_title(record)}. " if record else "Update available. " if update else ""
            spoken += news + ("Look at this. " if warnings else "") + ("The layout opened last." if is_opened else "")
            for column in range(6):
                cell = QTableWidgetItem(item.last_used or "-" if column == 2 else "")
                if column == 2:
                    cell.setForeground(QColor("#5d6671"))
                    cell.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                cell.setData(OPENED_ROLE, is_opened)
                cell.setData(WARN_ROLE, bool(warnings))
                if column == 1:
                    cell.setData(Qt.ItemDataRole.AccessibleTextRole, spoken.strip())
                if warnings:
                    cell.setToolTip("\n".join(warnings))
                table.setItem(row, column, cell)
            # The small preview.
            holder = QWidget()
            holder_row = QHBoxLayout(holder)
            holder_row.setContentsMargins(12, 6, 6, 6)
            if item.entry is not None:
                sketch = LayoutSketch(PREVIEW_SIZE[1], holder)
                sketch.set_layout(item.entry.screen, [area.region for area in item.entry.areas], item.entry.detections)
                sketch.setFixedWidth(PREVIEW_SIZE[0])
                holder_row.addWidget(sketch)
            else:
                empty = QLabel(holder)
                empty.setFixedSize(*PREVIEW_SIZE)
                empty.setStyleSheet("background-color: #e4e8ec; border-radius: 3px;")
                holder_row.addWidget(empty)
            table.setCellWidget(row, 0, _transparent(holder))
            # The name, and under it: the version (a downloaded layout has one), a bar, and the tags.
            name_box = QWidget()
            name_column = QVBoxLayout(name_box)
            name_column.setContentsMargins(4, 5, 4, 5)
            name_column.setSpacing(3)
            name = ElidedLabel(name_box)
            name.setStyleSheet("font-weight: bold; font-size: 13px; background: transparent;")
            name.set_full_text(item.name)
            name_column.addWidget(name)
            self._name_labels[item.path] = name
            under = QHBoxLayout()
            under.setSpacing(4)
            if version:
                version_label = QLabel(version, name_box)
                version_label.setStyleSheet(GREY)
                under.addWidget(version_label)
                if tags:
                    bar = QLabel("|", name_box)
                    bar.setStyleSheet(GREY)
                    under.addWidget(bar)
            for tag in tags:
                label = QLabel(tag, name_box)
                label.setStyleSheet(tag_style(tag))
                label.setFixedHeight(17)
                under.addWidget(label, 0, Qt.AlignmentFlag.AlignVCenter)
            under.addStretch()
            name_column.addLayout(under)
            table.setCellWidget(row, 1, _transparent(name_box))
            # The status: an Update tag when a newer version is shared.
            status_box = QWidget()
            status_row = QHBoxLayout(status_box)
            status_row.setContentsMargins(4, 0, 4, 0)
            if is_opened:
                open_chip = QLabel("Open now", status_box)
                open_chip.setStyleSheet(OPEN_NOW_CHIP)
                open_chip.setFixedHeight(18)
                status_row.addWidget(open_chip, 0, Qt.AlignmentFlag.AlignVCenter)
            if not item.last_used and not is_opened:
                new_chip = QLabel("New", status_box)  # Installed, but never opened yet.
                new_chip.setStyleSheet(NEW_CHIP)
                new_chip.setFixedHeight(18)
                status_row.addWidget(new_chip, 0, Qt.AlignmentFlag.AlignVCenter)
            if update:
                chip = QLabel(layout_catalog_service.go_back_title(record) if record else "Update", status_box)
                chip.setStyleSheet(CRITICAL_CHIP if record and record["critical"] else UPDATE_CHIP)
                chip.setFixedHeight(18)
                status_row.addWidget(chip, 0, Qt.AlignmentFlag.AlignVCenter)
            status_row.addStretch()
            table.setCellWidget(row, 3, _transparent(status_box))
            table.setCellWidget(row, 4, self._open_button(item, is_opened))  # Not transparent: its buttons take the presses themselves.
            if self._delete_mode:
                # Picking layouts to delete: a tick for each, the rest greyed out, a line through the name of a ticked one.
                holder = QWidget()
                holder_row = QHBoxLayout(holder)
                holder_row.setContentsMargins(0, 0, 0, 0)
                box = QCheckBox(holder)
                box.setAccessibleName(f"Delete {item.name}")
                box.setChecked(item.path in self._delete_ticked)
                box.toggled.connect(lambda ticked, path=item.path: self._on_delete_ticked(path, ticked))
                holder_row.addWidget(box, 0, Qt.AlignmentFlag.AlignCenter)
                table.setCellWidget(row, 5, holder)
                for column in range(5):
                    inside = table.cellWidget(row, column)  # (The last used time is text in the cell: it has no widget.)
                    if inside is not None:
                        inside.setEnabled(False)
                table.item(row, 2).setForeground(QColor("#9a9a9a"))
                self._strike(item.path, box.isChecked())
        table.blockSignals(False)
        if self._picked:
            self._select(self._picked)
        self._refresh_panel()
        self._set_message()
        if self._want_update:
            self._pick_update()

    def _open_button(self, item: LibraryItem, is_opened: bool = False) -> QWidget:
        """One button for a row, in the look of the program's ordinary buttons: Open on the left (Convert... for a layout from the
        previous version; Opened, greyed out, for the layout that is open now) and, joined to it, a small part with three dots that
        slides up the details of the layout."""
        holder = QWidget()
        row = QHBoxLayout(holder)
        row.setContentsMargins(6, 0, 10, 0)
        row.setSpacing(0)
        row.addStretch()
        old = item.kind == KIND_OLD
        opened = is_opened and not old
        main = QPushButton("Convert..." if old else "Opened" if opened else "Open", holder)
        main.setEnabled(not opened)
        main.setAccessibleName(f"{'Convert' if old else 'Opened' if opened else 'Open'} {item.name}")
        main.setAccessibleDescription(
            "Makes a new layout of this legacy layout. A legacy file inside My Layouts is deleted afterwards" if old
            else "Opens this layout, replacing the layout that is open. Asks about unsaved changes first")
        main.setFixedHeight(32)
        main.setMinimumWidth(84)
        main.clicked.connect(lambda: self._on_convert(item.path) if old else self._on_load(item.path))
        more = QPushButton(holder)
        more.setIcon(_dots_icon())
        more.setIconSize(QSize(18, 18))
        more.setFixedSize(32, 32)
        main.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        more.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        more.setAccessibleName(f"Info about {item.name}")
        more.setAccessibleDescription("Slides up the details of this layout: its preview, description, who made it and updates")
        more.setToolTip("Info")
        more.clicked.connect(lambda: self._on_info(item.path))
        grey = "background-color: #e1e1e1; color: #111111; border: 1px solid #adadad;"
        hover = "QPushButton:hover { background-color: #e5f1fb; border-color: #0078d4; }"
        off = "QPushButton:disabled { color: #8a8a8a; background-color: #ececec; border-color: #cfcfcf; }"
        focus = "QPushButton:focus { border: 2px solid #000000; }"
        main.setStyleSheet(
            f"QPushButton {{ {grey} padding: 0 14px; border-top-left-radius: 3px; border-bottom-left-radius: 3px; "
            f"border-top-right-radius: 0; border-bottom-right-radius: 0; }} {hover} {off} {focus}")
        # A layout with something to look at (the yellow line at its left) has its dots on a yellow background.
        warned = bool(find_warnings(item, self._here()))
        look = "background-color: #e0a526; color: #3a2500; border: 1px solid #c98f14;" if warned else grey  # The yellow of the Fix button.
        more_hover = "QPushButton:hover { background-color: #eab540; border-color: #c98f14; }" if warned else hover
        more.setStyleSheet(
            f"QPushButton {{ {look} border-left: 0; border-top-right-radius: 3px; border-bottom-right-radius: 3px; "
            f"border-top-left-radius: 0; border-bottom-left-radius: 0; }} {more_hover} {off} {focus}")
        row.addWidget(main)
        row.addWidget(more)
        return holder

    def _on_row_right_click(self, position) -> None:
        """Right click on a row: its details slide up. Not while layouts are being picked for deleting."""
        row = self._table.rowAt(position.y())
        if row < 0 and self._table.currentRow() >= 0 and not self._table.viewport().rect().contains(position):
            row = self._table.currentRow()
        self._toggle_info_of_row(row)

    def _toggle_info_of_row(self, row: int) -> None:
        """The details of the layout in this row slide up, or away when they are showing that layout already."""
        if self._delete_mode or not 0 <= row < len(self._rows):
            return
        path = self._rows[row].path
        if self._panel_open and self._picked == path:
            self._on_cancel()  # The same layout again: its details slide away.
            return
        self._on_info(path)

    def _on_info(self, path: str) -> None:
        """The small part of a row's button: shows (slides up) the details of that layout."""
        self._panel_open = True
        self._picked = path
        self._select(path)
        self._refresh_panel()

    def _set_message(self) -> None:
        """The line under the list: only for when there is nothing in the list."""
        if not self._items:
            self._message.setText(
                f"No layouts yet. Layouts saved in {MY_LAYOUTS_DIR} show up here. You can also download one in the Layout Browser.")
        else:
            self._message.setText("" if self._rows else "No layouts match.")
        self._message.setStyleSheet(SECONDARY_TEXT_STYLE)

    def _apply_search(self) -> None:
        self._fill_table()

    def _on_header(self, column: int) -> None:
        """A header was pressed: the list is sorted by it (pressed again: the other way round). The preview column does not sort."""
        if column == 0:
            return
        if column == self._sort_column:
            self._sort_reverse = not self._sort_reverse
        else:
            self._sort_column, self._sort_reverse = column, column == 2  # The last used one starts with the newest.
        self._table.horizontalHeader().setSortIndicator(
            column, Qt.SortOrder.DescendingOrder if self._sort_reverse else Qt.SortOrder.AscendingOrder
        )
        self._fill_table()

    # -- the side panel -------------------------------------------------------------------------------

    def _select(self, path: str) -> None:
        """Picks the row of a layout (and shows its panel)."""
        for row, item in enumerate(self._rows):
            if item.path == path:
                self._table.selectRow(row)
                self._table.setCurrentCell(row, 1)
                self._table.scrollToItem(self._table.item(row, 1))
                return

    def _on_row_selected(self) -> None:
        if self._delete_mode:
            return
        rows = {index.row() for index in self._table.selectedIndexes()}
        self._picked = self._rows[next(iter(rows))].path if rows and next(iter(rows)) < len(self._rows) else ""
        self._refresh_panel()

    def _on_row_double_click(self, row: int, column: int) -> None:
        """A double-click anywhere on a row opens the layout (renaming is done in the panel). Only with the left button: two quick
        right clicks are two presses of the details toggle, not a double-click."""
        if not QGuiApplication.mouseButtons() & Qt.MouseButton.RightButton:
            self._on_row_open(row)

    def _on_row_key(self, act: Callable[[str], None]) -> None:
        """F2 or Delete on the list: renames or deletes the picked layout."""
        row = self._table.currentRow()
        if not self._delete_mode and 0 <= row < len(self._rows):
            act(self._rows[row].path)

    def _open_first_match(self) -> None:
        """Enter in the search box opens the first layout it found."""
        if self._search.text().strip() and self._rows:
            self._on_row_open(0)

    def _on_row_open(self, row: int) -> None:
        """Opens the layout of a row (one from the previous version shows its details, since it has to be converted first)."""
        if self._delete_mode or not 0 <= row < len(self._rows):
            return
        if self._rows[row].kind == KIND_OLD:
            self._on_info(self._rows[row].path)  # It can't be opened: its details slide up, with what to do.
        else:
            self._on_load(self._rows[row].path)

    def _on_row_enter(self) -> None:
        """Enter on a row opens the layout."""
        self._on_row_open(self._table.currentRow())

    def _refresh_panel(self) -> None:
        """Shows the picked layout in the panel (or hides the panel when there is none)."""
        item = next((each for each in self._rows if each.path == self._picked), None)
        if item is None:
            self._panel_open = False
            self._detail.close_panel()
            return
        if not self._panel_open:
            return  # Picking a row only picks it: the details come when the dots of its button are pressed.
        current = self._current_path()
        mine = os.path.normcase(os.path.abspath(current)) if current else ""
        self._detail.show_item(
            item, self._here(), os.path.normcase(os.path.abspath(item.path)) == mine,
            self._updates.get(layout_catalog_service.origin_key(item.path)), layout_library_service.has_original(item.path),
        )

    def _on_cancel(self) -> None:
        """Closes the panel, and puts the focus on the list (not on something that is about to be hidden)."""
        self._table.setFocus()
        self._panel_open = False
        self._picked = ""
        self._table.clearSelection()
        self._detail.close_panel()

    # -- the buttons ------------------------------------------------------------------------------------

    def _on_load(self, path: str) -> None:
        self.layout_chosen.emit(path)

    def _on_share(self, path: str) -> None:
        """Share This Layout: the window for sending a layout in, with this layout picked."""
        from ui.layouts.submit_layout_dialog import SubmitLayoutDialog  # Here, since that window shows layouts with the browser's own panel.

        os.makedirs(layout_library_service.MY_LAYOUTS_FOLDER, exist_ok=True)
        if self._share_window is None or not self._share_window.isVisible():
            # No parent: the main window can then come in front of it.
            self._share_window = SubmitLayoutDialog(None, layout_library_service.MY_LAYOUTS_FOLDER, path, self._hotkey_service)
        self._show_share_window()

    def _show_share_window(self) -> None:
        self._share_window.showNormal()
        self._share_window.raise_()
        self._share_window.activateWindow()

    def close_share_window(self) -> bool:
        """Closes the window for sending a layout in, if it is open: it asks about a draft first. False when the person stays."""
        if self._share_window is None or not self._share_window.isVisible():
            return True
        self._show_share_window()
        self._share_window.reject()
        return not self._share_window.isVisible()

    def _on_open_folder(self) -> None:
        layout_library_service.make_folders()
        QDesktopServices.openUrl(QUrl.fromLocalFile(layout_library_service.ROOT_FOLDER))

    def _on_update(self, path: str) -> None:
        found = self._updates.get(layout_catalog_service.origin_key(path))
        if not found or self._update_flow.busy():
            return
        self._message.setText("Replacing..." if found[1].version < found[0] else "Updating...")
        self._message.setStyleSheet(SECONDARY_TEXT_STYLE)
        self._update_flow.start(path, found[1], found[0])  # Asks what to keep first when you changed the layout.

    def _on_merge_ready(self, pending) -> None:
        self._message.setText("")
        self.merge_ready.emit(pending)

    def update_applied(self, path: str) -> None:
        """A merged layout was saved: it is the new version now."""
        self._on_update_done(path, "")

    def _on_update_cancelled(self, _path: str) -> None:
        self._message.setText("")
        self._search.setFocus()

    def _on_update_done(self, path: str, error: str) -> None:
        if error:
            self._message.setText(error)
            self._message.setStyleSheet(ERROR_TEXT_STYLE)
            return
        self._updates.pop(layout_catalog_service.origin_key(path), None)
        self.updates_found.emit([entry.name for _have, entry in self._updates.values()])
        self._picked = path
        self._search.setFocus()
        self.reload()

    def _on_convert(self, path: str) -> None:
        """Convert...: with more legacy layouts in My Layouts, asks whether to convert them all or only this one. One summary at the end."""
        legacy = [item for item in self._items if item.kind == KIND_OLD and layout_library_service.is_inside_layouts(item.path)]
        chosen = next((item for item in legacy if item.path == path), None)
        paths = [path]
        if chosen is not None and len(legacy) > 1:
            lines = "".join(
                f"<li>{'<b>' if item.path == path else ''}{html.escape(item.name)}{'</b>' if item.path == path else ''}</li>" for item in legacy)
            box = QMessageBox(self)
            box.setWindowTitle("Convert Layouts")
            box.setIcon(QMessageBox.Icon.Question)
            box.setTextFormat(Qt.TextFormat.RichText)
            box.setText(f"You have {len(legacy)} legacy layouts. Convert all of them?<ul>{lines}</ul>The legacy files are deleted after converting.")
            everything = box.addButton("Yes, Convert All", QMessageBox.ButtonRole.AcceptRole)
            only = box.addButton(f"Only {chosen.name}", QMessageBox.ButtonRole.ActionRole)
            cancel = box.addButton(QMessageBox.StandardButton.Cancel)
            box.setDefaultButton(everything)
            box.setEscapeButton(cancel)
            box.exec()
            if box.clickedButton() is everything:
                paths = [item.path for item in legacy]
            elif box.clickedButton() is not only:
                return
        made: list[str] = []
        problems: list[str] = []
        notes_by_layout: list[str] = []
        target = ""
        for each in paths:
            name = os.path.basename(each)
            try:
                target, notes = layout_library_service.convert_old(each)
            except (OSError, ValueError, KeyError) as error:
                problems.append(f"{name}: {error}")
                continue
            made.append(os.path.basename(target))
            if notes:
                notes_by_layout.append(f"{name}:\n" + "\n".join(f"  \u2022 {note}" for note in notes))
        if made:
            text = (f"Made a new layout: {made[0]}." if len(made) == 1 else "Made new layouts:\n" + "\n".join(f"  \u2022 {name}" for name in made))
            if notes_by_layout:
                text += "\n\nNot carried over:\n" + "\n".join(notes_by_layout)
            if problems:
                text += "\n\nCouldn't convert:\n" + "\n".join(problems)
            QMessageBox.information(self, "Layout Converted", text)
        elif problems:
            QMessageBox.critical(self, "Convert Layout", "Couldn't convert:\n" + "\n".join(problems))
            return
        if target:
            self._picked = target
        self._search.setFocus()  # The list is made again: the focus is put where it stays.
        self.reload()

    def _on_fit(self, path: str) -> None:
        """Fix, or Change after it was fixed: the window where the way to fit the layout to this screen is picked. For a layout that was
        fitted before it starts from how the layout was made, so another way can be picked; Back to Original is in it too."""
        original = layout_library_service.original_copy(path)
        try:
            snapshot, report = layout_service.load_layout(original or path)
            if report is not None:
                raise ValueError("This layout is from the previous version. Convert it first.")
            dialog = FitLayoutDialog(self, snapshot, self._here(), "Use This and Save", can_restore=original is not None)
            if dialog.exec() != QDialog.DialogCode.Accepted:
                return
            if dialog.restored:
                layout_library_service.restore_original(path)
            else:
                if original is not None:
                    layout_library_service.restore_original(path)  # Fit it again from how it was made.
                layout_library_service.fit_to_screen(path, self._here(), dialog.mode, dialog.screens, dialog.pick, dialog.target)
        except (OSError, ValueError, KeyError) as error:
            QMessageBox.critical(self, "Fix the Size", f"Couldn't fit this layout:\n{error}")
            return
        self._search.setFocus()
        self.reload()

    def _on_restore(self, path: str) -> None:
        try:
            layout_library_service.restore_original(path)
        except OSError as error:
            QMessageBox.critical(self, "Back to Original", f"Couldn't put it back:\n{error}")
            return
        self._search.setFocus()
        self.reload()

    def _on_changes(self, path: str) -> None:
        found = self._updates.get(layout_catalog_service.origin_key(path))
        if found:
            LayoutChangesDialog(self, path, found[0], found[1]).exec()

    # -- deleting (the same way as on the Read Areas tab) ----------------------------------------------------

    def _strike(self, path: str, struck: bool) -> None:
        """A line through the name of a layout that is ticked for deleting (taken away when it is not)."""
        label = self._name_labels.get(path)
        if label is not None:
            font = label.font()
            font.setStrikeOut(struck)
            label.setFont(font)

    def _on_cell_clicked(self, row: int, column: int) -> None:
        """While layouts are picked for deleting, pressing a row ticks it (or takes the tick away)."""
        if self._delete_mode and column != 5 and 0 <= row < len(self._rows):
            holder = self._table.cellWidget(row, 5)
            box = holder.findChild(QCheckBox) if holder is not None else None
            if box is not None:
                box.toggle()

    def _on_delete_ticked(self, path: str, ticked: bool) -> None:
        (self._delete_ticked.add if ticked else self._delete_ticked.discard)(path)
        self._strike(path, ticked)
        self._update_delete_button()

    def _update_delete_button(self) -> None:
        if not self._delete_mode:
            self._delete_button.setText("Delete...")
            self._delete_button.setStyleSheet("")
            self._delete_button.setEnabled(True)
            return
        count = len(self._delete_ticked)
        # Red only once it really deletes.
        self._delete_button.setStyleSheet(DANGER_BUTTON_STYLE)
        self._delete_button.setText(f"Delete Selected ({count})")
        self._delete_button.setEnabled(count > 0)

    def _on_delete_clicked(self) -> None:
        if not self._delete_mode:
            self._delete_mode = True
            self._delete_ticked = set()
            self._picked = ""
            self._table.clearSelection()
            self._table.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
            self._panel_open = False
            self._detail.close_panel()
            self._table.setColumnHidden(5, False)
            self._cancel_delete.show()
            for button in (self._new_button, self._folder_button):
                button.setEnabled(False)  # Only the ticks (and the buttons for deleting) work now.
            self._fill_table()
            self._update_delete_button()
            first = self._table.cellWidget(0, 5) if self._rows else None
            if first is not None:
                first.findChild(QCheckBox).setFocus(Qt.FocusReason.OtherFocusReason)
            return
        doomed = [item for item in self._items if item.path in self._delete_ticked]
        if self._ask_and_delete(doomed):
            self._exit_delete_mode()
            self.reload()

    def _on_delete_one(self, path: str) -> None:
        """Delete... in a layout's panel."""
        if not self._ask_and_delete([item for item in self._items if item.path == path]):
            return
        self._search.setFocus(Qt.FocusReason.OtherFocusReason)  # Before the panel with the pressed button goes away.
        self._picked = ""
        self._panel_open = False
        self._detail.close_panel()
        self.reload()

    def _on_rename(self, path: str) -> None:
        old = os.path.splitext(os.path.basename(path))[0]
        name, accepted = QInputDialog.getText(self, "Rename Layout", "New name:", text=old)
        if not accepted:
            return
        try:
            target = layout_library_service.rename_layout(path, name)
        except (OSError, ValueError) as error:
            QMessageBox.warning(self, "Rename Layout", f"Couldn't rename it. {error}")
            return
        if target == path:
            return
        self.layout_renamed.emit(path, target)
        self._show_changed(target, f"Renamed to {os.path.splitext(os.path.basename(target))[0]}.")

    def name_new(self, path: str) -> None:
        """A layout that was just made: asks for its name right away (Cancel keeps the one it has), then lists and picks it."""
        old = os.path.splitext(os.path.basename(path))[0]
        name, accepted = QInputDialog.getText(self, "New Layout", "Name of the new layout:", text=old)
        if accepted:
            try:
                target = layout_library_service.rename_layout(path, name)
            except (OSError, ValueError) as error:
                QMessageBox.warning(self, "New Layout", f"Couldn't use that name. {error}")
                target = path
            if target != path:
                self.layout_renamed.emit(path, target)
                path = target
        self.say(f"Made and opened {os.path.splitext(os.path.basename(path))[0]}. Go to Read Areas to set it up.")
        self.show_new(path)

    def _on_duplicate(self, path: str) -> None:
        try:
            target = layout_library_service.duplicate_layout(path)
        except OSError as error:
            QMessageBox.warning(self, "Duplicate Layout", f"Couldn't copy it. {error}")
            return
        self._show_changed(target, f"Made {os.path.splitext(os.path.basename(target))[0]}.")

    def _show_changed(self, path: str, note: str) -> None:
        """After a layout got a new file: the list is read again with that one picked."""
        self._search.setFocus(Qt.FocusReason.OtherFocusReason)  # The panel is made again: the focus is put where it stays.
        self._picked = path
        self._panel_open = False
        self._detail.close_panel()
        self.say(note)
        self.reload()

    def _ask_and_delete(self, doomed: list) -> bool:
        """Asks, then moves these layouts to the recycle bin. False when there is nothing to delete or the answer is no."""
        if not doomed:
            return False
        names = "\n".join(f"  {item.name}" for item in doomed)
        which = "this layout" if len(doomed) == 1 else f"these {len(doomed)} layouts"
        words = f"Delete {which}?" + chr(10) + names + chr(10) * 2 + "They go to the recycle bin, so you can take them back from there."
        current = self._current_path()
        if current and any(layout_catalog_service.origin_key(item.path) == layout_catalog_service.origin_key(current) for item in doomed):
            words += chr(10) * 2 + "One of them is open now. It stays loaded, and saving it makes the file again."
        box = QMessageBox(QMessageBox.Icon.Warning, "Delete Layouts", words, parent=self)
        delete = box.addButton("Delete", QMessageBox.ButtonRole.DestructiveRole)
        cancel = box.addButton("Cancel", QMessageBox.ButtonRole.RejectRole)
        box.setDefaultButton(cancel)
        box.setEscapeButton(cancel)
        box.exec()
        if box.clickedButton() is not delete:
            return False
        problems = []
        for item in doomed:
            try:
                if QFile.moveToTrash(item.path):
                    layout_library_service.forget(item.path)
                else:
                    layout_library_service.remove_file(item.path)  # No recycle bin here: it is deleted.
            except OSError as error:
                problems.append(f"{item.name}: {error}")
        if problems:
            QMessageBox.critical(self, "Delete Layouts", "Some could not be deleted:\n" + "\n".join(problems))
        self._items = [item for item in self._items if os.path.exists(item.path)]  # What is gone is not listed while the list is read again.
        return True

    def _exit_delete_mode(self) -> None:
        if not self._delete_mode:
            return
        self._delete_mode = False
        self._delete_ticked = set()
        self._table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self._table.setColumnHidden(5, True)
        self._cancel_delete.hide()
        for button in (self._new_button, self._folder_button):
            button.setEnabled(True)
        self._fill_table()
        self._update_delete_button()
        self._delete_button.setFocus(Qt.FocusReason.OtherFocusReason)

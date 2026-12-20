"""Layout Browser: shared layouts as cards (a sketch of the boxes, the maker's GitHub picture and name, the screen it was
made for, a few tags), with a search bar. Pressing a card opens a panel with everything in it and a button that downloads
and loads it. The work (reading the list, downloading, working out what is in a layout) is in
services/layouts/layout_catalog_service.py; this page shows it and asks."""
import base64
import dataclasses
import html
import logging
import os
import re
import threading
import time
from collections.abc import Callable

from PySide6.QtCore import QEvent, QPoint, QSize, Qt, QTimer, Signal
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent, QColor, QPainter, QPainterPath, QPixmap
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QFormLayout,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from services.addons import addon_icons, addon_service
from services.automation import read_service
from services.layouts import layout_news_service, missing_parts_service
from services.layouts import description_markup, download_counter, layout_catalog_service, layout_library_service, layout_update_merge_service
from services.ocr import tesseract_service
from services.system import web
from services.speech.tts_service import SPEED_DEFAULT, SPEED_MAX, SPEED_MIN, TtsService
from services.layouts.layout_catalog_service import CatalogEntry
from ui.layouts.changelog_view import ChangelogView, ContributorsStrip
from ui.widgets.offline_note import OfflineNote
from ui.widgets.wait_bar import DOWNLOAD_BAR_FILLED, DOWNLOAD_BAR_SIZE, WaitBar
from ui.constants import ADD_BUTTON_STYLE, ERROR_TEXT_STYLE, PILL_STYLE, SECONDARY_TEXT_STYLE, SUCCESS_TEXT_STYLE
from ui.widgets.elided_label import ElidedLabel, ElidedParagraph
from ui.hotkeys.hotkey_button import format_hotkey
from ui.help.how_to_use_window import CHECK_MS, QUIET_LOOKS, stop_icon
from ui.layouts.layout_areas_table import AreasTable, hotkey_line
from ui.layouts.layout_preview_dialog import LayoutPreviewDialog
from ui.widgets.play_icon import play_icon
from ui.widgets.step_slider import StepSlider
from ui.voices.voice_columns import VoiceComboBox
from ui.layouts.description_view import DescriptionView
from ui.widgets.fold_section import FoldSection
from ui.layouts.layout_sketch import LayoutSketch, legend_row
from ui.widgets.slide_panel import SlidePanel
from ui.layouts.text_rules_preview_dialog import TextRulesPreviewDialog
from ui.layouts.update_merge_flow import UpdateFlow

# The play buttons next to the descriptions: the program's blue, with a white triangle (or square while playing).
PLAY_ICON_COLOR = "#ffffff"
PLAY_BUTTON_STYLE = (
    "QPushButton { background-color: #1a5fb4; border: 1px solid #1a5fb4; border-radius: 3px; }"
    "QPushButton:hover { background-color: #164f94; }"
    "QPushButton:focus { border: 2px solid #000000; }"
)
CARD_MIN_WIDTH = 240  # Small enough for three across in the window the program starts with.
CARD_WIDTH = 300  # How wide a card is, less when the window is narrower.
CARD_GAP = 12
AVATAR_SIZE = 32
# The list is read again when the page is shown and it is older than this.
REFRESH_AFTER_SECONDS = 300
# The voice and speed chosen for reading descriptions, kept while the app runs.
_reader_last: dict = {"voice": None, "speed": SPEED_DEFAULT}
DOWNLOAD_FOLDER = layout_library_service.DOWNLOAD_FOLDER
TAG_STYLE = f"background-color: #e3eef9; color: #1a4f8b; {PILL_STYLE}"
# The tags about automations (combos, Detection Areas, auto monitoring) have their own color, so they stand out.
# The titles of the parts of the panel (Text Rules, Automations and so on); the smaller titles inside them (Description:) are 13.
SECTION_SIZE = 17
AUTOMATION_TAG_STYLE = f"background-color: #ece9f7; color: #4a3b8f; {PILL_STYLE}"


def shown_tags(entry: CatalogEntry) -> list[str]:
    """The few tags shown for a layout, grouped: what it is for, how many areas it has, whether it has automations (the
    panel says which) and Text Rules. There is no tag for translation: everyone can translate everything with their own languages."""
    tags = [entry.category]
    if entry.areas:
        tags.append(f"{len(entry.areas)} Area{'s' if len(entry.areas) != 1 else ''}")
    if entry.automations or entry.detections:
        tags.append("Automations")
    if entry.text_rules:
        tags.append("Text Rules")
    return tags


# The tags in the side panel are larger than on a tile.
DETECTION_PICTURE_HEIGHT = 16  # The picture of a Detection Area in the list is this tall: a small preview, half of what it is in the Automations tab.
PANEL_TAG_SIZE = " font-size: 11px; padding: 2px 8px; border-radius: 4px;"


def tag_style(tag: str) -> str:
    """The look of a tag: the automations one in purple, the rest in blue."""
    return AUTOMATION_TAG_STYLE if tag == "Automations" else TAG_STYLE
CARD_STYLE = (
    "QPushButton#layoutCard { background-color: #ffffff; border: 1px solid #b9c7d6; border-radius: 8px; text-align: left; }"
    "QPushButton#layoutCard:hover { border-color: #1a5fb4; background-color: #f6f9fd; }"
    "QPushButton#layoutCard:focus { border: 2px solid #1a5fb4; }"
)


# A layout that is downloaded has a green outline, like an add-on that is installed.
DOWNLOADED_CARD_STYLE = "QPushButton#layoutCard { border: 2px solid #3aa35e; }"


LOADING_WORDS = "Loading Layouts from GitHub Repo..."
REFRESH_BAR_MS = 1200


def downloads_words(count: int) -> str:
    """"1,280 Downloads" ("1 Download" for one)."""
    return f"{max(count, 0):,} Download{'s' if count != 1 else ''}"


def _discard(widget: QWidget) -> None:
    """Takes a widget out of the panel at once (hidden and let go of), and lets Qt delete it when it is next free to."""
    widget.hide()
    widget.setParent(None)
    widget.deleteLater()


def screen_words(screen: dict | None) -> str:
    """"1920 x 1080", or "Screen size not said"."""
    if not screen:
        return "Screen size not said"
    screens = f", spans {screen['screens']} screens" if int(screen.get("screens") or 1) > 1 else ""
    return f"{screen['width']} x {screen['height']}{screens}"


def _by_version(entry: CatalogEntry, total: int, counted: dict[int, int]) -> dict[int, int]:
    """The downloads of each version. What the total has beyond the versions that were counted (downloads from before each version had its
    own count) goes to the first version. Empty when the counter does not say."""
    if not counted:
        return {}
    found = {info.version: counted.get(info.version, 0) for info in entry.all_versions()}
    extra = total - sum(found.values())
    if extra > 0 and found:
        first = min(found)
        found[first] += extra
    return found


def avatar(maker: str, size: int = AVATAR_SIZE) -> QPixmap | None:
    """The maker's GitHub picture as a circle, if it has been fetched."""
    path = addon_icons.cached_path(f"avatar-{maker.lower()}") if maker else None
    picture = QPixmap(path) if path else QPixmap()
    if picture.isNull():
        return None
    picture = picture.scaled(size, size, Qt.AspectRatioMode.KeepAspectRatioByExpanding, Qt.TransformationMode.SmoothTransformation)
    round_picture = QPixmap(size, size)
    round_picture.fill(Qt.GlobalColor.transparent)
    painter = QPainter(round_picture)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    clip = QPainterPath()
    clip.addEllipse(0, 0, size, size)
    painter.setClipPath(clip)
    painter.drawPixmap(0, 0, picture)
    painter.end()
    return round_picture


def _avatar_label(size: int, parent: QWidget) -> QLabel:
    label = QLabel(parent)
    label.setFixedSize(size, size)
    label.setAlignment(Qt.AlignmentFlag.AlignCenter)
    label.setStyleSheet(f"background-color: #c9ced4; border-radius: {size // 2}px; color: #4a4f55; font-weight: bold;")
    return label


def _show_avatar(label: QLabel, maker: str, size: int) -> None:
    picture = avatar(maker, size)
    if picture is not None:
        label.setPixmap(picture)
        label.setStyleSheet("background: transparent;")
        label.setText("")
    else:
        label.setText(maker[:1].upper())


def search_text(entry: CatalogEntry) -> str:
    """Everything a search looks through, lowercase."""
    areas = [f"{area.name} {area.kind} {format_hotkey(area.hotkey) if area.hotkey else ''}" for area in entry.areas]
    return " ".join([
        entry.name, entry.game, entry.maker, entry.category, description_markup.plain(entry.description), screen_words(entry.screen), *entry.tags,
        *entry.automations, *entry.uses, *areas,
    ]).lower()


NEWER_NOTE_STYLE = "color: #1b7a34; font-weight: bold;"
GO_BACK_STYLE = "background-color: #fff4dc; color: #5c3a00; border: 1px solid #e0a526; border-radius: 5px; padding: 6px 8px;"
GO_BACK_CRITICAL_STYLE = "background-color: #fdecea; color: #7a1010; border: 1px solid #c62828; border-radius: 5px; padding: 6px 8px;"

class LayoutCard(QPushButton):
    def __init__(self, entry: CatalogEntry, parent: QWidget) -> None:
        super().__init__(parent)
        self.entry = entry
        self.setObjectName("layoutCard")
        self.setStyleSheet(CARD_STYLE)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.setAccessibleName(f"{entry.name}, by {entry.maker}" if entry.maker else entry.name)
        self.setAccessibleDescription(". ".join(filter(None, [screen_words(entry.screen), ", ".join(entry.tags), description_markup.one_line(entry.description)])))
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 10, 12, 10)
        layout.setSpacing(6)

        top = QHBoxLayout()
        top.setSpacing(8)
        self._avatar = _avatar_label(AVATAR_SIZE, self)
        _show_avatar(self._avatar, entry.maker, AVATAR_SIZE)
        top.addWidget(self._avatar)
        words = QVBoxLayout()
        words.setSpacing(0)
        name = ElidedLabel(self)
        name.set_full_text(entry.name)
        name.setStyleSheet("font-weight: bold; font-size: 13px; background: transparent;")
        words.addWidget(name)
        maker = ElidedLabel(self)
        maker.set_full_text(f"by {entry.maker}" if entry.maker else "")
        maker.setStyleSheet(f"{SECONDARY_TEXT_STYLE} background: transparent;")
        words.addWidget(maker)
        top.addLayout(words, 1)
        # "New": added since the browser was last looked at (see layout_news_service).
        self._new_label = QLabel("New", self)
        self._new_label.setStyleSheet("background-color: #e6f0ff; color: #1f4f9e; border-radius: 9px; padding: 0 7px; font-size: 10px; font-weight: bold;")
        self._new_label.setVisible(False)
        top.addWidget(self._new_label, 0, Qt.AlignmentFlag.AlignTop)
        self._installed_label = QLabel("Installed", self)
        self._installed_label.setStyleSheet(f"{SUCCESS_TEXT_STYLE} font-size: 11px; background: transparent;")
        top.addWidget(self._installed_label, 0, Qt.AlignmentFlag.AlignTop)
        layout.addLayout(top)

        sketch = LayoutSketch(84, self)
        sketch.set_layout(entry.screen, [area.region for area in entry.areas], entry.detections)
        layout.addWidget(sketch)

        # The screen size is only in the panel. Here: the version (after the first, in bold) and the file size.
        facts = QHBoxLayout()
        facts.setSpacing(6)
        self._version_label = QLabel(f"Version {entry.version}", self)
        self._version_label.setVisible(entry.version > 1)
        facts.addWidget(self._version_label)
        self._size_label = QLabel(layout_catalog_service.format_size(entry.size) if entry.size else "", self)
        self._size_label.setStyleSheet(f"{SECONDARY_TEXT_STYLE} font-size: 11px; background: transparent;")
        self._size_label.setVisible(bool(entry.size))
        facts.addWidget(self._size_label)
        facts.addStretch()
        layout.addLayout(facts)
        self.is_new = False  # Added since the browser was last looked at (see mark_new).
        self.mark_downloaded(None)

        # Every tag is shown, on up to two lines: a tag goes on the second line when the first has no room left.
        # What the layout is for is not here: it is at the bottom right.
        rows: list[QHBoxLayout] = [QHBoxLayout(), QHBoxLayout()]
        room = CARD_MIN_WIDTH - 24
        used = 0
        row = 0
        for tag in shown_tags(entry)[1:]:
            label = QLabel(tag, self)
            label.setStyleSheet(tag_style(tag))
            width = label.sizeHint().width() + 4
            if row == 0 and used and used + width > room:
                row = 1
                used = 0
            used += width
            rows[row].addWidget(label)
        for tags in rows:
            tags.setSpacing(4)
            tags.addStretch()
            layout.addLayout(tags)

        about = ElidedParagraph(2, self)
        about.set_full_text(entry.short_description or description_markup.one_line(entry.description))
        about.setStyleSheet(f"{SECONDARY_TEXT_STYLE} font-size: 11px; background: transparent;")
        layout.addWidget(about)
        layout.addStretch()
        # The bottom: how many times it has been downloaded at the left, and what it is for at the right.
        bottom = QHBoxLayout()
        downloaded = QLabel(downloads_words(entry.downloads), self)
        downloaded.setStyleSheet(f"{SECONDARY_TEXT_STYLE} font-size: 11px; background: transparent;")
        bottom.addWidget(downloaded)
        bottom.addStretch()
        kind = QLabel(entry.category, self)
        kind.setStyleSheet(tag_style(entry.category))
        bottom.addWidget(kind)
        layout.addLayout(bottom)
        for child in self.findChildren(QLabel):
            child.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
        self.setFixedHeight(self.needed_height())

    def needed_height(self) -> int:
        """How tall the card has to be to hold what is on it (no more: there is no empty room under the text)."""
        return self.layout().minimumSize().height() + 2

    def refresh_avatar(self) -> None:
        _show_avatar(self._avatar, self.entry.maker, AVATAR_SIZE)

    def mark_new(self, new: bool) -> None:
        """A small "New" tag on a layout that was added since the browser was last looked at."""
        self.is_new = new
        self._new_label.setVisible(new)
        self.mark_downloaded(self._have)  # The words a screen reader says are made again, with "new" in them.

    def mark_downloaded(self, have: int | None) -> None:
        """Shows whether this layout is downloaded: a green outline, like an add-on you have, and "Installed" at the top right. have: the version that was downloaded
        (None: it is not). The version is in bold, and yellow when a newer version than the one downloaded is shared."""
        self._have = have
        newer = have is not None and self.entry.version > have
        record = layout_catalog_service.go_back(self.entry, have) if have is not None else None
        self.installed = have is not None  # For the Hide Installed Layouts box.
        self._installed_label.setVisible(have is not None)
        self.setStyleSheet(CARD_STYLE + (DOWNLOADED_CARD_STYLE if have is not None else ""))
        self._version_label.setStyleSheet(
            "font-size: 11px; font-weight: bold; background-color: #fff4dc; color: #8a5200; padding: 0 4px;" if newer
            else "font-size: 11px; font-weight: bold; background: transparent; color: #5d6671;")
        self._version_label.setText(f"Version {self.entry.version}" + (f"  \u00b7  {layout_catalog_service.go_back_title(record)}" if record else ""))
        if record:
            self._version_label.setStyleSheet(
                "font-size: 11px; font-weight: bold; padding: 0 4px; "
                + ("background-color: #c62828; color: #ffffff;" if record["critical"] else "background-color: #fff4dc; color: #8a5200;"))
        self._version_label.setVisible(self.entry.version > 1 or newer or record is not None)
        self._size_label.setText(("\u00b7  " if not self._version_label.isHidden() and self.entry.size else "")
                                 + (layout_catalog_service.format_size(self.entry.size) if self.entry.size else ""))
        name = f"{self.entry.name}, by {self.entry.maker}" if self.entry.maker else self.entry.name
        self.setAccessibleName(name + (", new" if self.is_new else "") + (", installed" if have is not None else "") + (", a newer version is out" if newer else "")
                               + (f", {layout_catalog_service.go_back_title(record)}" if record else ""))


# What "any translator" shows: the pictures of these four, in a square, in place of one picture.
TRANSLATOR_PICTURES = ("argos", "opusmt", "translate", "ollama")


def addon_kind(key: str) -> str:
    """Which kind of add-on an id is, as the Add-ons tab groups them: a voice engine, a translator, else an OCR engine."""
    if key in ("piper", "kokoro"):
        return addon_service.VOICE_ENGINE
    return addon_service.TRANSLATOR if key == "translator" else addon_service.OCR_ENGINE


def addon_icon_site(key: str) -> str:
    """The web page to take an add-on's picture from (the one its tile on the Add-ons tab uses), or "" for none."""
    if key in ("piper", "kokoro", "rapidocr", "ctranslate2", "argos", "opusmt"):
        return addon_service.page_url(addon_service.source(key))
    if key == "tesseract":
        return tesseract_service.SOURCE_PAGE
    return addon_icons.SERVICE_SITES.get(key, "")


def _translator_square(size: int) -> QPixmap | None:
    """The pictures of the first four translators in a 2 by 2 square, or None when none has arrived yet."""
    square = QPixmap(size, size)
    square.fill(Qt.GlobalColor.transparent)
    painter = QPainter(square)
    half = size // 2
    drawn = 0
    for index, key in enumerate(TRANSLATOR_PICTURES):
        site = addon_icon_site(key)
        path = addon_icons.cached_path(key, site) if site else None
        picture = QPixmap(path) if path else QPixmap()
        if picture.isNull():
            painter.fillRect((index % 2) * half + 1, (index // 2) * half + 1, half - 2, half - 2, QColor("#c9ced4"))
            continue
        drawn += 1
        painter.drawPixmap(
            (index % 2) * half, (index // 2) * half,
            picture.scaled(half - 1, half - 1, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation),
        )
    painter.end()
    return square if drawn else None


class AddonUsedTile(QFrame):
    """An add-on a layout uses: its picture and its name, in a small tile like the ones on the Add-ons tab."""

    def __init__(self, key: str, name: str, parent: QWidget, here: bool | None = None) -> None:
        """here: whether the add-on is on this computer (green border), is not (yellow border), or None (not said)."""
        super().__init__(parent)
        self.key = key
        self.setObjectName("addonUsedTile")
        border = {True: "2px solid #3aa35e", False: "2px solid #e0a526", None: "1px solid #b9c7d6"}[here]
        fill = "#fff4dc" if here is False else "#ffffff"
        self.setStyleSheet(f"#addonUsedTile {{ background-color: {fill}; border: {border}; border-radius: 8px; }}")
        status = {True: ", you have it", False: ", missing", None: ""}[here]
        self.setAccessibleName(name + status)
        self.setToolTip(name + status.replace(", ", ": ").capitalize() if status else name)
        row = QHBoxLayout(self)
        row.setContentsMargins(8, 6, 12, 6)
        row.setSpacing(8)
        self._icon = QLabel(self)
        self._icon.setFixedSize(28, 28)
        self._icon.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._icon.setStyleSheet("background-color: #c9ced4; border-radius: 6px; color: #4a4f55; font-size: 9px; font-weight: bold;")
        self._icon.setText("" if key == "translator" else name[:2].upper())
        row.addWidget(self._icon)
        label = QLabel(name, self)
        label.setStyleSheet("font-weight: bold; background: transparent;")
        row.addWidget(label)
        self.refresh_icon()

    def _show_translators(self) -> None:
        square = _translator_square(28)
        if square is not None:
            self._icon.setText("")
            self._icon.setStyleSheet("background: transparent;")
            self._icon.setPixmap(square)

    def refresh_icon(self) -> None:
        if self.key == "translator":
            self._show_translators()
            return
        site = addon_icon_site(self.key)
        path = addon_icons.cached_path(self.key, site) if site else None
        picture = QPixmap(path) if path else QPixmap()
        if not picture.isNull():
            self._icon.setText("")
            self._icon.setStyleSheet("background: transparent;")
            self._icon.setPixmap(picture.scaled(28, 28, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))


class FactsStrip(QFrame):
    """Four boxes one under the other (at the right of the preview): what screen it was made for, the version, the file size and how many
    have downloaded it. The first one is yellow when the layout needs fitting to this screen, so the yellow note under the tags reads as
    being about it."""

    WIDTH = 104

    def __init__(self, parent: QWidget) -> None:
        super().__init__(parent)
        self.setObjectName("factsStrip")
        self.setStyleSheet("#factsStrip { border: 1px solid #dde1e6; border-radius: 4px; background: transparent; }")
        self.setFixedWidth(self.WIDTH)
        row = QVBoxLayout(self)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(0)
        self._cells: list[tuple[QWidget, QLabel, QLabel]] = []
        for index, title in enumerate(("Made for", "Version", "Size", "All time")):
            cell = QWidget(self)
            column = QVBoxLayout(cell)
            column.setContentsMargins(8, 4, 8, 4)
            column.setSpacing(0)
            heading = QLabel(title.upper(), cell)
            heading.setStyleSheet("font-size: 9px; font-weight: bold; color: #5d6671; background: transparent; border: 0;")
            value = QLabel("", cell)
            value.setWordWrap(True)
            value.setStyleSheet("font-size: 12px; background: transparent; border: 0;")
            column.addWidget(heading)
            column.addWidget(value)
            column.addStretch()
            cell.setObjectName(f"factsCell{index}")
            row.addWidget(cell)
            self._cells.append((cell, heading, value))
        row.addStretch()

    def set_facts(self, made_for: str, version: str, size: str, downloads: str, needs_fitting: bool) -> None:
        for index, ((cell, heading, value), text) in enumerate(zip(self._cells, (made_for, version, size, downloads))):
            yellow = needs_fitting and index == 0
            if yellow:
                text += " *"  # The star: it may need resizing (the hint over the box says so).
            value.setText(text)
            value.setAccessibleName(f"Total downloads of all versions: {text}" if index == 3 else text)
            # One hint, on the box itself (a hint on the small labels in it would take their small text size).
            hint = "* May need resizing in\nMy Layouts after you download it." if yellow else ""
            cell.setToolTip(hint)
            heading.setToolTip("")
            value.setToolTip("")
            cell.setAccessibleDescription(hint.replace("\n", " "))
            left = "" if index == 0 else "border-top: 1px solid #dde1e6;"
            fill = "background-color: #fff4dc;" if yellow else "background: transparent;"
            cell.setStyleSheet(f"#{cell.objectName()} {{ {fill} {left} }}")
            color = "#8a5200" if yellow else "#1d2127"
            value.setStyleSheet(f"font-size: 12px; background: transparent; border: 0; color: {color};")
            heading.setStyleSheet(f"font-size: 9px; font-weight: bold; background: transparent; border: 0; color: {'#8a5200' if yellow else '#5d6671'};")


class LayoutPanel(SlidePanel):
    """Everything about one layout, with the button that downloads and loads it."""

    my_layouts_requested = Signal()
    download_requested = Signal(object, int)  # The layout and the version picked.
    edited = Signal()  # A text box of an editable panel was changed.
    leave_changed = Signal()  # A tick of an editable panel was changed: what is kept of the layout.
    _icon_ready = Signal()
    _fetch_progress = Signal(float, str)  # Getting what is missing: how far, and what is being fetched.
    _fetch_done = Signal(object)  # The lines of what failed (an empty list: all went well), or None when it was cancelled.

    PANEL_WIDTH = 430
    MOST_WIDTH = 640  # It grows to this when what it shows needs the room (so there is no slider sideways), and no more.

    def __init__(
        self, parent: QWidget, tts_service: TtsService | None, reader: Callable[[], tuple[str | None, int]], editable: bool = False,
        preview: bool = False, quick_text: Callable[[], str] | None = None,
    ) -> None:
        """reader: gives the voice (None: the one in use) and the speed the descriptions are read with. editable: the panel is
        shown as it is, but the name, game, kind, version and the three descriptions are text boxes, and it has no Close, Download
        or play buttons. The reviewer program shows it that way, to look at a layout as it will be and change its words.
        preview: shown only to look at (the Submit window's live preview): no Close, Download or version choice."""
        super().__init__(parent, "layoutPanel")
        self._tts = tts_service
        self._reader = reader
        self._editable = editable
        self._quick_text = quick_text  # What the Listen button of a voice says (set in Voice Manager, under the dropdown to try).
        self._preview = preview
        # What is being read to the listener now: the play button that started it.
        self._playing: QPushButton | None = None
        self._quiet = 0
        self._speech_timer = QTimer(self)
        self._speech_timer.setInterval(CHECK_MS)
        self._speech_timer.timeout.connect(self._check_speech)
        self.closed.connect(self._stop_speaking)
        self._entry: CatalogEntry | None = None
        self._addon_tiles: list[AddonUsedTile] = []
        self._icon_ready.connect(self._refresh_addon_icons)
        self._fetch_progress.connect(self._on_fetch_progress)
        self._fetch_done.connect(self._on_fetch_done)
        self._fetching = False
        outer = QVBoxLayout(self)
        outer.setContentsMargins(16, 14, 16, 14)
        outer.setSpacing(8)

        header = QHBoxLayout()
        self._avatar = _avatar_label(44, self)
        header.addWidget(self._avatar)
        words = QVBoxLayout()
        words.setSpacing(0)
        if editable:
            self._title = QLineEdit(self)
            self._title.setStyleSheet("font-size: 16px; font-weight: bold;")
            self._title.setAccessibleName("Name")
            self._title.textChanged.connect(lambda _text: self.edited.emit())
        else:
            self._title = QLabel("", self)
            self._title.setStyleSheet("font-size: 16px; font-weight: bold;")
            self._title.setWordWrap(True)
        words.addWidget(self._title)
        self._notes: dict[str, QLabel] = {}  # What the reviewer is told about each part, shown right under that part (editable only).
        self._item_notes: dict[str, QLabel] = {}  # The same for one combo, Detection Area or the monitoring line: "combo:<name>" and so on.
        if editable:
            words.addWidget(self._note("name", self))
        self._by = QLabel("", self)
        self._by.setStyleSheet(SECONDARY_TEXT_STYLE)
        # "by sue" is a link to their GitHub page (like their name in the Changelog); Tab reaches it, Enter opens it.
        self._by.setTextFormat(Qt.TextFormat.RichText)
        self._by.setOpenExternalLinks(True)
        self._by.setTextInteractionFlags(
            Qt.TextInteractionFlag.LinksAccessibleByMouse | Qt.TextInteractionFlag.LinksAccessibleByKeyboard
        )
        words.addWidget(self._by)
        # When more than one person made versions of the layout: their pictures, stacked. Pressing one opens their GitHub page.
        self._contributors = ContributorsStrip(self)
        words.addWidget(self._contributors)
        header.addLayout(words, 1)
        # At the right: Close, and under it Changelog.
        buttons = QVBoxLayout()
        buttons.setSpacing(4)
        self._close_button = QPushButton("Close", self)
        self._close_button.setAccessibleDescription("Close this layout's details")
        self._close_button.clicked.connect(self.slide_out)
        self._close_button.setVisible(not editable and not preview)
        buttons.addWidget(self._close_button)
        self._changelog_button = QPushButton("Changelog", self)
        self._changelog_button.setAccessibleDescription("Shows who made the layout and what each version changed, the newest first")
        self._changelog_button.setCheckable(True)
        self._changelog_button.toggled.connect(self._show_changelog)
        self._changelog_button.setVisible(not editable and not preview)
        buttons.addWidget(self._changelog_button)
        buttons.addStretch()
        header.addLayout(buttons)
        outer.addLayout(header)

        scroll = QScrollArea(self)
        self._body_scroll = scroll
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        body = QWidget()
        scroll.setWidget(body)
        layout = QVBoxLayout(body)
        layout.setContentsMargins(3, 0, 8, 0)
        layout.setSpacing(8)
        if editable:
            # What is not said in the panel itself but is part of the layout's entry.
            form = QFormLayout()
            self._game = QLineEdit(body)
            self._game.setAccessibleName("Game or program")
            self._kind = QComboBox(body)
            self._kind.setAccessibleName("What it is for")
            for category in layout_catalog_service.CATEGORIES:
                self._kind.addItem(category, category)
            self._version = QSpinBox(body)
            self._version.setRange(1, 9999)
            self._version.setAccessibleName("Version")
            self._version.setMaximumWidth(90)
            # Whether it replaces a layout the same person shared before. The reviewer can tick it if the sender forgot.
            self._is_update = QCheckBox("This is an update of a layout shared before", body)
            self._is_update.toggled.connect(lambda _checked: self.edited.emit())
            version_row = QHBoxLayout()
            version_row.addWidget(self._version)
            version_row.addWidget(self._is_update)
            version_row.addStretch()
            form.addRow("Game or Program:", self._game)
            self._notes_form = form  # Its notes take no room while they are empty.
            form.addRow("", self._note("game", body))
            form.addRow("It Is for:", self._kind)
            form.addRow("Version:", version_row)
            form.addRow("", self._note("version", body))
            self._game.textChanged.connect(lambda _text: self.edited.emit())
            self._kind.currentIndexChanged.connect(lambda _index: self.edited.emit())
            self._version.valueChanged.connect(lambda _value: self.edited.emit())
            layout.addLayout(form)
        # The preview (it can be pressed to see it larger) at the left, the four boxes of facts at its right.
        top_row = QHBoxLayout()
        top_row.setSpacing(10)
        preview_column = QVBoxLayout()
        preview_column.setSpacing(4)
        self._sketch = LayoutSketch(150, body, clickable=True, hint="Click to see it larger")
        self._sketch.clicked.connect(self._enlarge)
        preview_column.addWidget(self._sketch)
        preview_column.addStretch()
        top_row.addLayout(preview_column, 1)
        self._strip = FactsStrip(body)
        self._strip.setVisible(not editable)
        top_row.addWidget(self._strip, 0, Qt.AlignmentFlag.AlignTop)
        layout.addLayout(top_row)
        # Under them: the tags.
        self._tags = QHBoxLayout()
        self._tags.setSpacing(8)
        layout.addLayout(self._tags)
        self._description = self._speakable("Description:", body)
        layout.addWidget(self._description[0])
        if editable:
            layout.addWidget(self._note("description", body))
        self._addons_tick: QCheckBox | None = None
        if editable:
            self._addons_heading, self._addons_tick = self._heading_with_tick("Add-ons Used:", body)
        else:
            self._addons_heading = self._heading("Add-ons Used:", body)
        layout.addWidget(self._addons_heading)
        if editable:
            layout.addWidget(self._note("addons", body))
        self._addons_box = QVBoxLayout()
        self._addons_box.setSpacing(4)
        layout.addLayout(self._addons_box)
        self._voices_tick = QCheckBox("Keep the voice of each area", body)
        self._voices_tick.setChecked(True)
        self._voices_tick.setVisible(False)
        self._voices_tick.toggled.connect(lambda _checked: self.leave_changed.emit())
        self.leave_changed.connect(self._show_tags)
        layout.addWidget(self._voices_tick)

        # The rest opens and closes. (The reviewer's panel shows all of it, each part with a tick of its own.)
        self._areas_fold = FoldSection("Read Areas and Hotkeys" if editable else "Read Areas, Voices and Hotkeys", body, always_open=editable)
        if editable:
            self._areas_fold.body.addWidget(self._heading("Read Areas and Hotkeys", body, SECTION_SIZE))
        # An editable panel has a tick before each part of the layout, to keep it (ticked) or leave it out (not ticked).
        self._table = AreasTable("Read Areas and their hotkeys", body, ticks=editable)
        self._table.ticks_changed.connect(self.leave_changed)
        self._table.listen_requested.connect(self._on_listen_voice)
        self._areas_fold.body.addWidget(self._table)
        # What the solid and the dashed boxes of the preview are (a Read Area, a Detection Area): under the table, at the right.
        self._legend_slot = QVBoxLayout()
        self._legend_slot.setContentsMargins(0, 0, 0, 0)
        self._areas_fold.body.addLayout(self._legend_slot)
        if editable:
            self._areas_fold.body.addWidget(self._note("areas", body))
        layout.addWidget(self._areas_fold)

        self._automation_ticks: list[tuple[QCheckBox, str, str]] = []  # (the tick, "combo", "detection" or "monitor", the name)
        self._rule_ticks: list[tuple[QCheckBox, str]] = []  # (the tick, "text_replacement" or "text_filters")
        self._automations_tick: QCheckBox | None = None
        self._rules_tick: QCheckBox | None = None
        self._automations_heading = FoldSection("Automations", body, always_open=editable)
        if editable:
            heading, self._automations_tick = self._heading_with_tick("Automations", body)
            self._automations_tick.toggled.connect(lambda checked: self._section_toggled(checked, [t for t, _k, _n in self._automation_ticks]))
            self._automations_heading.body.addWidget(heading)
            self._automations_heading.body.addWidget(self._note("automations", body))
        # In an editable panel, a layout with no automations says so here.
        self._automations_none = QLabel("This layout has no automations.", body)
        self._automations_none.setStyleSheet(SECONDARY_TEXT_STYLE)
        self._automations_none.hide()
        self._automations_heading.body.addWidget(self._automations_none)
        self._automations = QVBoxLayout()
        self._automations.setSpacing(2)
        self._automations_heading.body.addLayout(self._automations)
        layout.addWidget(self._automations_heading)

        self._rules_heading = FoldSection("Text Rules", body, always_open=editable)
        if editable:
            heading, self._rules_tick = self._heading_with_tick("Text Rules", body)
            self._rules_tick.toggled.connect(lambda checked: self._section_toggled(checked, [t for t, _k in self._rule_ticks]))
            self._rules_heading.body.addWidget(heading)
            self._rules_heading.body.addWidget(self._note("text_rules", body))
        self._rules_none = QLabel("This layout has no Text Rules.", body)
        self._rules_none.setStyleSheet(SECONDARY_TEXT_STYLE)
        self._rules_none.hide()
        self._rules_heading.body.addWidget(self._rules_none)
        self._text_rules = QLabel("", body)
        self._text_rules.setWordWrap(True)
        self._rules_heading.body.addWidget(self._text_rules)
        self._rules_rows = QVBoxLayout()
        self._rules_rows.setSpacing(2)
        self._rules_heading.body.addLayout(self._rules_rows)
        rules_row = QHBoxLayout()
        self._rules_button = QPushButton("See the Text Rules...", body)
        self._rules_button.setAccessibleDescription("Opens the layout's Text Replacement rules, its ignored words and which Text Filters are on")
        self._rules_button.clicked.connect(self._show_text_rules)
        rules_row.addWidget(self._rules_button)
        rules_row.addStretch()
        self._rules_heading.body.addLayout(rules_row)
        layout.addWidget(self._rules_heading)

        self._translation_tick: QCheckBox | None = None
        self._translation_heading = FoldSection("Translation", body, always_open=editable)
        if editable:
            heading, self._translation_tick = self._heading_with_tick("Translation", body)
            self._translation_heading.body.addWidget(heading)
            self._translation_heading.body.addWidget(self._note("translation", body))
        self._translations = QLabel("", body)
        self._translations.setWordWrap(True)
        self._translation_heading.body.addWidget(self._translations)
        layout.addWidget(self._translation_heading)
        layout.addStretch()
        for fold in (self._areas_fold, self._automations_heading, self._rules_heading, self._translation_heading):
            fold.button.toggled.connect(lambda checked, fold=fold: self._on_fold_toggled(fold, checked))
        outer.addWidget(scroll, 1)
        self._changelog_view = ChangelogView(self)
        self._changelog_view.hide()
        outer.addWidget(self._changelog_view, 1)

        self._status = QLabel("", self)
        self._status.setWordWrap(True)
        self._status.setStyleSheet(SECONDARY_TEXT_STYLE)
        self._status.setVisible(not editable and not preview)
        outer.addWidget(self._status)
        self._download_button = QPushButton("Download to My Layouts", self)
        self._download_button.setVisible(not editable and not preview)
        self._download_button.setAccessibleDescription(
            "Downloads this layout into My Layouts, under Downloaded. It is not opened: open it from My Layouts"
        )
        self._download_button.clicked.connect(self._on_download)
        self._newer_note = QLabel("", self)
        self._newer_note.setWordWrap(True)
        self._newer_note.setStyleSheet(NEWER_NOTE_STYLE)
        self._newer_note.hide()
        outer.addWidget(self._newer_note)
        # After a download: a button to the window where it is opened.
        self._my_layouts_button = QPushButton("Go to My Layouts", self)
        self._my_layouts_button.setAccessibleDescription("Shows your layouts, where you open this one")
        self._my_layouts_button.clicked.connect(self.my_layouts_requested)
        self._my_layouts_button.hide()
        outer.addWidget(self._my_layouts_button)
        # The version to get at the left, the button at its right.
        self._versions_row = QWidget(self)
        versions_box = QHBoxLayout(self._versions_row)
        versions_box.setContentsMargins(0, 0, 0, 0)
        versions_box.setSpacing(8)
        self._version_pick = QComboBox(self._versions_row)
        self._version_pick.setAccessibleName("Version to download")
        self._version_pick.setMinimumWidth(190)
        versions_box.addWidget(self._version_pick)
        self._version_pick.currentIndexChanged.connect(lambda _index: self._update_button())
        versions_box.addWidget(self._download_button, 1)
        self._versions_row.setVisible(not editable and not preview)
        outer.addWidget(self._versions_row)
        self._downloaded_version: int | None = None
        # The Submit window's preview has every part open, so what is missing or wrong is easier to see.
        if preview:
            for fold in (self._areas_fold, self._automations_heading, self._rules_heading, self._translation_heading):
                fold.button.setChecked(True)
        self.focus_widget = self._close_button

    def _on_listen_voice(self, voice: str) -> None:
        """The tiny Listen button of an area: the voice says the Quick Listen text (the one set in Voice Manager)."""
        from ui.voices.test_texts import QUICK_LISTEN_DEFAULT

        self._stop_speaking()
        text = (self._quick_text() if self._quick_text is not None else "") or QUICK_LISTEN_DEFAULT
        try:
            read_service.speak_text(self._tts, text, voice)
        except (ValueError, RuntimeError, OSError):
            self.set_status("This voice can't speak right now.", error=True)

    @staticmethod
    def _monitor_line_words(shown: str) -> str:
        """"Starts monitoring with game.exe" as rich text, with the program in bold (a layout opened later asks about the program, so
        there is no marking here)."""
        program = shown.removeprefix("Starts monitoring with ")
        return f"\u2022 Starts monitoring with <b>{html.escape(program)}</b>"

    def _detection_line(self, name: str, thumbnail: str) -> QWidget:
        """A Detection Area: its name, and its picture small beside it (as small as in Automations) when the list has it."""
        box = QWidget(self)
        row = QHBoxLayout(box)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(8)
        row.addWidget(QLabel(f"\u2022 {name}", box))
        picture = QPixmap()
        if thumbnail and picture.loadFromData(base64.b64decode(thumbnail)):
            shown = QLabel(box)
            shown.setPixmap(picture.scaledToHeight(DETECTION_PICTURE_HEIGHT, Qt.TransformationMode.SmoothTransformation))
            shown.setStyleSheet("border: 1px solid #9aa1a9;")
            shown.setAccessibleName(f"What {name} looks for")
            row.addWidget(shown)
        row.addStretch()
        return box

    def _monitor_line(self, shown: str) -> QLabel:
        label = QLabel(self._monitor_line_words(shown), self)
        label.setTextFormat(Qt.TextFormat.RichText)
        label.setWordWrap(True)
        label.setAccessibleName(shown)
        return label

    def scroll_value(self) -> int:
        """How far the panel is scrolled."""
        return self._body_scroll.verticalScrollBar().value()

    def set_scroll_value(self, value: int) -> None:
        self._body_scroll.verticalScrollBar().setValue(value)

    def _speakable(self, title: str, parent: QWidget) -> tuple[QWidget, QPushButton, QLabel]:
        """A piece of the maker's words: a bold title, and under it the words with a play button at their left. Returns the whole
        block (to show or hide), its play button and its words."""
        block = QWidget(parent)
        column = QVBoxLayout(block)
        column.setContentsMargins(0, 0, 0, 0)
        column.setSpacing(2)
        column.addWidget(self._heading(title, block, 15))
        # The play button at the left of the words, at the top of them.
        row = QHBoxLayout()
        row.setSpacing(8)
        button = QPushButton(block)
        button.setIcon(play_icon(PLAY_ICON_COLOR))
        button.setStyleSheet(PLAY_BUTTON_STYLE)
        button.setIconSize(QSize(10, 10))
        button.setFixedSize(22, 20)
        button.setVisible(not self._editable and self._tts is not None)
        row.addWidget(button, 0, Qt.AlignmentFlag.AlignTop)
        if self._editable:
            words = QPlainTextEdit(block)
            words.setFixedHeight(64)
            words.setAccessibleName(title.removesuffix(":"))
            words.textChanged.connect(self.edited.emit)
        else:
            words = DescriptionView(block)
        row.addWidget(words, 1)
        column.addLayout(row)
        button.clicked.connect(lambda _checked=False, button=button, words=words: self._on_play(button, words))
        return block, button, words

    @staticmethod
    def _set_speakable(speakable: tuple[QWidget, QPushButton, QLabel], text: str, always: bool = False) -> None:
        """Puts words in a block. A block with no words is hidden, unless `always` (an editable panel shows the box to write in)."""
        block, button, words = speakable
        block.setVisible(bool(text) or always)
        if isinstance(words, QPlainTextEdit):
            words.blockSignals(True)
            words.setPlainText(text)
            words.blockSignals(False)
        else:
            words.setText(text)
        button.setAccessibleName(f"Listen to the description: {description_markup.plain(text)[:60]}")

    def _note(self, where: str | None, parent: QWidget) -> QLabel:
        """A place under a part of the panel for what the reviewer is told about it (hidden until there is something)."""
        label = QLabel("", parent)
        label.setWordWrap(True)
        label.setTextFormat(Qt.TextFormat.RichText)
        label.hide()
        if where is not None:
            self._notes[where] = label
        return label

    def show_notes(self, findings: list[tuple[str, str, str]]) -> None:
        """Shows what the reviewer is told, each under the part it is about. findings: (level, where, words) each. The ones about the
        whole layout (no place) are not shown here."""
        colors = {"problem": "#c62828", "warning": "#b26a00", "note": "#555555"}
        labels = {**self._notes, **self._item_notes}
        sections = {"area": "areas", "combo": "automations", "detection": "automations", "monitor": "automations"}

        def place_of(place: str) -> str:
            # One that has no place of its own (an area, or something that is not in the panel) goes under its part.
            return place if place in labels else sections.get(place.split(":")[0], place)

        for where, label in labels.items():
            mine = [(level, words) for level, place, words in findings if place_of(place) == where]
            label.setVisible(bool(mine))
            if where in ("game", "version"):
                self._notes_form.setRowVisible(label, bool(mine))
            label.setText("<br>".join(f'<span style="color:{colors[level]}">\u25cf {html.escape(words)}</span>' for level, words in mine))
            label.setAccessibleName("Look at: " + " ".join(words for _level, words in mine) if mine else "")

    def _heading_with_tick(self, text: str, parent: QWidget) -> tuple[QWidget, QCheckBox]:
        """A title with a tick before it, ticked: the part under it is kept."""
        box = QWidget(parent)
        row = QHBoxLayout(box)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(6)
        tick = QCheckBox(box)
        tick.setChecked(True)
        tick.setAccessibleName(f"Keep: {text}")
        tick.toggled.connect(lambda _checked: self.leave_changed.emit())
        row.addWidget(tick)
        row.addWidget(self._heading(text, box, SECTION_SIZE))
        row.addStretch()
        return box, tick

    def _tick_row(self, widget: QWidget, name: str) -> tuple[QWidget, QCheckBox]:
        """A line of the panel with a tick before it, ticked."""
        row_box = QWidget(self)
        row = QHBoxLayout(row_box)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(6)
        tick = QCheckBox(row_box)
        tick.setChecked(True)
        tick.setAccessibleName(f"Keep: {name}")
        tick.toggled.connect(lambda _checked: self.leave_changed.emit())
        row.addWidget(tick)
        row.addWidget(widget, 1)
        return row_box, tick

    @staticmethod
    def _section_toggled(kept: bool, ticks: list[QCheckBox]) -> None:
        """The tick of a whole section: unticked, every part of it is left out (and their own ticks wait, greyed out)."""
        for tick in ticks:
            tick.setEnabled(kept)

    def leave_out(self):
        """What the ticks of an editable panel leave out of the layout (what is not ticked), as a LeaveOut."""
        from services.layouts.leave_out_service import LeaveOut

        leave = LeaveOut(areas=self._table.unticked())
        rules_out = self._rules_tick is not None and self._rules_tick.isVisible() and not self._rules_tick.isChecked()
        for tick, key in self._rule_ticks:
            if rules_out or not tick.isChecked():
                setattr(leave, key, True)
        automations_out = self._automations_tick is not None and self._automations_tick.isVisible() and not self._automations_tick.isChecked()
        for tick, kind, name in self._automation_ticks:
            if tick.isChecked() and not automations_out:
                continue
            if kind == "combo":
                leave.combos.add(name)
            elif kind == "detection":
                leave.detections.add(name)
            else:
                leave.auto_monitor = True
        leave.translation = self._translation_tick is not None and self._translation_tick.isVisible() and not self._translation_tick.isChecked()
        leave.addons = self._addons_tick is not None and self._addons_tick.isVisible() and not self._addons_tick.isChecked()
        leave.voices = self._voices_tick.isVisible() and not self._voices_tick.isChecked()
        return leave

    def apply_leave(self, leave) -> None:
        """Takes the ticks away from what a LeaveOut leaves out (the other way round from leave_out), for a panel just filled."""
        for tick, key in self._rule_ticks:
            tick.setChecked(not getattr(leave, key))
        for tick, kind, name in self._automation_ticks:
            out = leave.auto_monitor if kind == "monitor" else name in (leave.combos if kind == "combo" else leave.detections)
            tick.setChecked(not out)
        for tick, out in ((self._translation_tick, leave.translation), (self._addons_tick, leave.addons), (self._voices_tick, leave.voices)):
            if tick is not None and tick.isVisible():
                tick.setChecked(not out)
        self._table.untick(leave.areas)
        # A section with all of its parts left out has its own tick taken away too, as when it is unticked by hand.
        for section, parts in ((self._rules_tick, [t for t, _k in self._rule_ticks]), (self._automations_tick, [t for t, _k, _n in self._automation_ticks])):
            if section is not None and parts and not any(tick.isChecked() for tick in parts):
                section.setChecked(False)

    def set_update(self, is_update: bool) -> None:
        """Ticks or clears the box of an editable panel that says the layout is an update."""
        self._is_update.blockSignals(True)
        self._is_update.setChecked(is_update)
        self._is_update.blockSignals(False)

    def edited_details(self) -> dict:
        """What the text boxes of an editable panel say now, in the shape of a submission's details."""
        return {
            "name": self._title.text().strip(), "game": self._game.text().strip(), "category": self._kind.currentData(),
            "version": self._version.value(), "is_update": self._is_update.isChecked(),
            "description": self._description[2].toPlainText().strip(),
            "text_rules_note": self._entry.text_rules_note if self._entry else "",
            "automations_note": self._entry.automations_note if self._entry else "",
        }

    def _on_play(self, button: QPushButton, words: QLabel) -> None:
        """A play button reads its words aloud; pressed while it is being read, it stops."""
        if self._playing is button:
            self._stop_speaking()
            return
        self._stop_speaking()
        self._playing = button
        button.setIcon(stop_icon(PLAY_ICON_COLOR))
        self._quiet = 0
        try:
            voice, speed = self._reader()
            read_service.speak_text(
                self._tts, words.text() if isinstance(words, DescriptionView) else description_markup.plain(words.toPlainText()), voice, speed=speed,
            )
        except Exception:
            logging.getLogger(__name__).warning("Couldn't read the description aloud", exc_info=True)
            self._stop_speaking()
            return
        self._speech_timer.start()

    def _check_speech(self) -> None:
        """Puts the play button back once the voice has been quiet for a moment."""
        try:
            busy = self._tts.is_speaking() or self._tts.is_generating()
        except RuntimeError:
            busy = False
        self._quiet = 0 if busy else self._quiet + 1
        if self._quiet >= QUIET_LOOKS:
            self._stop_speaking(stop_voice=False)

    def _stop_speaking(self, stop_voice: bool = True) -> None:
        self._speech_timer.stop()
        if self._playing is not None:
            if stop_voice:
                read_service.stop_reading(self._tts)
            self._playing.setIcon(play_icon(PLAY_ICON_COLOR))
            self._playing = None

    @staticmethod
    def _heading(text: str, parent: QWidget, size: int = 13) -> QLabel:
        label = QLabel(text, parent)
        label.setStyleSheet(f"font-weight: bold; font-size: {size}px; margin-top: 6px; padding-left: 1px;")
        label.setIndent(0)
        return label

    def show_entry(self, entry: CatalogEntry) -> None:
        self._entry = entry
        # Every layout opens at its top, whatever the one before was scrolled to (once the new words have made it the right height).
        self._body_scroll.verticalScrollBar().setValue(0)
        QTimer.singleShot(0, lambda: self._body_scroll.verticalScrollBar().setValue(0))
        if self._editable:
            for widget in (self._title, self._game, self._kind, self._version):
                widget.blockSignals(True)
            self._title.setText(entry.name)
            self._game.setText(entry.game)
            self._kind.setCurrentIndex(max(self._kind.findData(entry.category), 0))
            self._version.setValue(entry.version)
            for widget in (self._title, self._game, self._kind, self._version):
                widget.blockSignals(False)
        else:
            self._title.setText(entry.name)
        maker = html.escape(entry.maker)
        linked = not self._editable and not self._preview and bool(entry.maker)
        by_words = (f'by <a href="https://github.com/{maker}" style="color: #1a5fb4;">{maker}</a>' if linked else f"by {maker}") if entry.maker else ""
        details = [by_words, f"added {html.escape(entry.added)}" if entry.added else ""]
        self._by.setText(", ".join(part for part in details if part))
        if linked:
            self._by.setToolTip(f"Opens {entry.maker}'s GitHub page")
        if not self._editable and not self._preview:
            self._contributors.set_entry(entry)
            self._changelog_view.set_entry(entry)
            self._changelog_button.setChecked(False)
            self._show_changelog(False)
        while self._legend_slot.count():
            item = self._legend_slot.takeAt(0)
            if item.widget() is not None:
                _discard(item.widget())
        self._legend_slot.addWidget(
            legend_row(self, any(area.region for area in entry.areas), bool(entry.detections), 12, vertical=True), 0, Qt.AlignmentFlag.AlignRight)
        _show_avatar(self._avatar, entry.maker, 44)
        self._sketch.set_layout(entry.screen, [area.region for area in entry.areas], entry.detections)
        # It needs fitting only when it is not made for the screen (or the screens) that this computer has.
        from ui.layouts.fit_layout_dialog import needs_resizing, this_computer_screens

        mine = this_computer_screens()
        needs_fitting = needs_resizing(entry.screen, mine) and not self._editable
        made_for = screen_words(entry.screen) if entry.screen else "Not said"
        self._strip.set_facts(
            made_for, str(entry.version), layout_catalog_service.format_size(entry.size) if entry.size else "Not said",
            downloads_words(entry.downloads), needs_fitting,
        )
        self._stop_speaking()
        self._set_speakable(self._description, entry.description if self._editable else (entry.description or "No description."), self._editable)
        self._areas_fold.set_count(len(entry.areas))
        self._automations_heading.set_count(len(entry.automations))
        self._rules_heading.set_count(len(entry.text_rules))
        self._translation_heading.set_count(len(entry.translations))
        voices = None
        if not self._editable:
            # The voice of each area under its name, and (where there is a voice to listen with) a tiny Listen button.
            system = self._tts.system_voices() if self._tts is not None else []
            voices = [
                (area.voice, layout_catalog_service.voice_here(area.voice, system) if area.voice and self._tts is not None else None,
                 layout_catalog_service.voice_missing_words(area.voice) if area.voice else "")
                for area in entry.areas
            ]
        self._table.set_areas([(area.name, area.kind, area.hotkey) for area in entry.areas], voices, listen=self._tts is not None)
        while self._automations.count():
            item = self._automations.takeAt(0)
            if item.widget() is not None:
                _discard(item.widget())
        self._automation_ticks = []
        self._item_notes = {}
        thumbs = dict(zip(entry.detection_names, entry.detection_thumbs))  # The small picture of each Detection Area, by its name.
        # Detection Areas first, then Combos, each under a small title with the kind taken off its lines; anything else comes last.
        groups = (("Detection Area:", "Detection Area: ", "detection"), ("Combo:", "Combo: ", "combo"), ("", "", "monitor"))
        for title, prefix, kind in groups:
            lines = [
                line for line in entry.automations
                if (line.startswith(prefix) if prefix else not line.startswith(("Detection Area: ", "Combo: ")))
            ]
            if not lines:
                continue
            if title:
                heading = QLabel(title, self)
                heading.setStyleSheet("color: #000000; font-size: 12px; font-weight: bold; margin-top: 4px;")
                self._automations.addWidget(heading)
            for line in lines:
                shown = line[len(prefix):]
                if kind == "monitor":
                    line_widget = self._monitor_line(shown)
                elif kind == "detection":
                    line_widget = self._detection_line(shown, thumbs.get(shown, ""))
                else:
                    line_widget = hotkey_line(shown, self, show_unset=kind == "combo")
                if not self._editable:
                    self._automations.addWidget(line_widget)
                    continue
                combo = re.match(r"^(.*?)(?: \(hotkey .*\))?$", shown)
                row_box, tick = self._tick_row(line_widget, line)
                item_name = combo.group(1) if kind != "monitor" else ""
                self._automation_ticks.append((tick, kind, item_name))
                self._automations.addWidget(row_box)
                self._item_notes[f"{kind}:{item_name}" if item_name else "monitor"] = note = self._note(None, self)
                self._automations.addWidget(note)
        # A layout with no automations has no part for them in the panel.
        self._automations_heading.setVisible(bool(entry.automations) or self._editable)
        if self._automations_tick is not None:
            self._automations_tick.blockSignals(True)
            self._automations_tick.setChecked(True)
            self._automations_tick.blockSignals(False)
            self._automations_tick.setVisible(bool(entry.automations))
        self._automations_none.setVisible(self._editable and not entry.automations)
        self._rules_heading.setVisible(bool(entry.text_rules) or self._editable)
        if self._rules_tick is not None:
            self._rules_tick.blockSignals(True)
            self._rules_tick.setChecked(True)
            self._rules_tick.blockSignals(False)
            self._rules_tick.setVisible(bool(entry.text_rules))
        self._rules_none.setVisible(self._editable and not entry.text_rules)
        self._text_rules.setVisible(bool(entry.text_rules) and not self._editable)
        self._text_rules.setText("\n".join(f"\u2022 {line}" for line in entry.text_rules))
        self._clear(self._rules_rows)
        self._rule_ticks = []
        if self._editable:
            for line in entry.text_rules:
                key = "text_replacement" if line.startswith("Text Replacement") else "text_filters"
                row_box, tick = self._tick_row(QLabel(line, self), line)
                self._rule_ticks.append((tick, key))
                self._rules_rows.addWidget(row_box)
        # Only when the list has the rules in full: a list read before they were added to it has none, and Refresh gets the new one.
        detail = entry.text_rules_detail
        self._rules_button.setVisible(bool(entry.text_rules) and bool(detail.get("replacements") or detail.get("ignored_words") or detail.get("filters")))
        self._translation_heading.setVisible(bool(entry.translations))
        if self._translation_tick is not None:
            self._translation_tick.blockSignals(True)
            self._translation_tick.setChecked(True)
            self._translation_tick.blockSignals(False)
        if self._addons_tick is not None:
            self._addons_tick.blockSignals(True)
            self._addons_tick.setChecked(True)
            self._addons_tick.blockSignals(False)
            self._addons_tick.setVisible(bool(entry.addons))
        self._voices_tick.blockSignals(True)
        self._voices_tick.setChecked(True)
        self._voices_tick.blockSignals(False)
        self._voices_tick.setVisible(self._editable and any(line.startswith("Voice:") for line in entry.uses))
        self._translations.setVisible(bool(entry.translations))
        self._translations.setText("\n".join(f"\u2022 {line}" for line in entry.translations))
        self._show_addons(entry)
        self._downloaded_version = None
        self._fill_versions()
        self._my_layouts_button.hide()
        self._show_tags()
        self._status.setText("")
        self._download_button.setEnabled(True)

    def _show_tags(self) -> None:
        """The tags under the description. In an editable panel, a part that is unticked has no tag."""
        entry = self._entry
        if entry is None:
            return
        tags = shown_tags(entry)
        if self._editable:
            leave = self.leave_out()
            kept_areas = len(entry.areas) - len(leave.areas)
            rules_out = bool(self._rule_ticks) and all(getattr(leave, key) for _tick, key in self._rule_ticks)
            automations_out = bool(self._automation_ticks) and all(
                (leave.auto_monitor if kind == "monitor" else name in (leave.combos if kind == "combo" else leave.detections))
                for _tick, kind, name in self._automation_ticks
            )
            tags = [
                f"{kept_areas} Area{'s' if kept_areas != 1 else ''}" if re.fullmatch(r"\d+ Areas?", tag) else tag
                for tag in tags
                if not (tag == "Text Rules" and rules_out) and not (tag == "Automations" and automations_out)
            ]
        while self._tags.count():
            item = self._tags.takeAt(0)
            if item.widget() is not None:
                _discard(item.widget())
        # What it is for (Game, Program, Other) is the first tag: it goes first, then a bar, then the other tags.
        if tags:
            kind = QLabel(tags[0], self)
            kind.setStyleSheet(tag_style(tags[0]) + PANEL_TAG_SIZE)
            self._tags.addWidget(kind)
            if len(tags) > 1:
                bar = QLabel("|", self)
                bar.setStyleSheet(f"{SECONDARY_TEXT_STYLE} font-size: 14px;")
                bar.setAccessibleName("")
                self._tags.addWidget(bar)
        for tag in tags[1:]:
            label = QLabel(tag, self)
            label.setStyleSheet(tag_style(tag) + PANEL_TAG_SIZE)
            self._tags.addWidget(label)
        self._tags.addStretch()

    def panel_width(self, page_width: int) -> int:
        """As narrow as PANEL_WIDTH, but never so narrow that the panel needs a slider sideways: what is shown (the voices, the names of the
        parts) decides how wide it has to be, up to MOST_WIDTH."""
        body = self._body_scroll.widget()
        need = body.minimumSizeHint().width() + 32 + 8 + self._body_scroll.verticalScrollBar().sizeHint().width() + 4
        return min(max(self.PANEL_WIDTH, min(need, self.MOST_WIDTH)), page_width)

    def _on_fold_toggled(self, fold: QWidget, opened: bool) -> None:
        """A part was opened or closed: the width the panel needs may have changed, and an opened part is scrolled into view."""
        QTimer.singleShot(0, self.fit_to_page)
        if opened:
            QTimer.singleShot(40, lambda: self._scroll_to(fold))

    def _scroll_to(self, part: QWidget) -> None:
        """Scrolls so that the part that was just opened is seen: all of it when it fits, else from its top."""
        bar = self._body_scroll.verticalScrollBar()
        top = part.mapTo(self._body_scroll.widget(), QPoint(0, 0)).y()
        bottom = top + part.height()
        wanted = max(bar.value(), bottom - self._body_scroll.viewport().height() + 8)
        bar.setValue(min(wanted, top - 8))

    def _show_changelog(self, shown: bool) -> None:
        """The Changelog button swaps the layout's details for who made it and what each version changed (and back)."""
        self._body_scroll.setVisible(not shown)
        self._changelog_view.setVisible(shown)
        self._changelog_button.setText("Back to the Layout" if shown else "Changelog")

    def set_status(self, text: str, error: bool = False) -> None:
        self._status.setText(text)
        self._status.setStyleSheet(ERROR_TEXT_STYLE if error else SECONDARY_TEXT_STYLE)
        if text:
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self._status, text))

    def refresh_downloaded(self) -> None:
        """After a download: the list of versions marks the one that was downloaded."""
        if self._entry is not None:
            have = layout_catalog_service.download_of(self._entry)
            self.set_downloaded(have[1] if have else None)

    def show_downloaded_note(self, shown: bool) -> None:
        """After a download, a button to My Layouts shows (and goes away when another layout is shown)."""
        self._my_layouts_button.setVisible(shown)

    def set_downloaded(self, have: int | None) -> None:
        """Tells the panel which version of this layout was downloaded before (None: none was). The list of versions marks it,
        and a note says when a newer one is shared."""
        self._downloaded_version = have
        self._fill_versions()

    def _fill_versions(self) -> None:
        """The versions to pick from: the newest first and picked, each older one after it, and the one downloaded before marked."""
        entry, have = self._entry, self._downloaded_version
        self._version_pick.blockSignals(True)
        self._version_pick.clear()
        if entry is not None:
            for index, item in enumerate(entry.all_versions()):
                words = (f"Version {item.version}" + (" (newest)" if index == 0 else "") + (" (you have this)" if item.version == have else "")
                         + (f", {layout_catalog_service.format_size(item.size)}" if item.size else ""))
                self._version_pick.addItem(words, item.version)
        self._version_pick.setCurrentIndex(0)
        self._version_pick.blockSignals(False)
        self._update_button()
        newest = entry.version if entry is not None else 0
        record = layout_catalog_service.go_back(entry, have) if entry is not None and have is not None else None
        if record is not None:
            # A warning: a box (yellow, red when critical) with the title on its own line and the maker's words under it.
            self._newer_note.setStyleSheet(GO_BACK_CRITICAL_STYLE if record["critical"] else GO_BACK_STYLE)
            self._newer_note.setTextFormat(Qt.TextFormat.RichText)
            self._newer_note.setText(
                f"<b>{html.escape(layout_catalog_service.go_back_heading(record, have))}</b><br>"
                f"Reason:<br>{html.escape(record['reason']).replace(chr(10), '<br>')}")
            self._newer_note.setAccessibleName(f"{layout_catalog_service.go_back_heading(record, have)}. Reason: {record['reason']}")
            self._newer_note.show()
        elif have is not None and have < newest:
            self._newer_note.setStyleSheet(NEWER_NOTE_STYLE)
            self._newer_note.setTextFormat(Qt.TextFormat.PlainText)
            self._newer_note.setText(f"You have version {have} of this layout. Version {newest} is new.")
            self._newer_note.setAccessibleName("")
            self._newer_note.show()
        else:
            self._newer_note.hide()

    def action_words(self) -> tuple[str, str, str]:
        """What pressing the button does, in words: (the button, while it works, when it is done). A layout you already have is updated,
        not downloaded: the version picked is newer than the one you have."""
        have, picked = self._downloaded_version, int(self._version_pick.currentData() or 0)
        if have is None or not picked:
            return "Download to My Layouts", "Downloading...", "Downloaded. Find it in My Layouts, under Downloaded."
        found = layout_catalog_service.download_of(self._entry) if self._entry is not None else None
        merging = found is not None and picked != have and layout_update_merge_service.will_merge(found[0], self._entry)  # You changed it: it asks what to keep.
        if picked > have:
            return (f"Merge with Version {picked}..." if merging else f"Update to Version {picked}", "Updating...",
                    f"Updated to version {picked}. Find it in My Layouts, under Downloaded. "
                    + ("Your changes you kept are in it." if merging else "The copy you had before was replaced."))
        if picked == have:
            return "Download Again", "Downloading...", "Downloaded again. Find it in My Layouts, under Downloaded."
        return (f"Merge with Version {picked}..." if merging else f"Replace with Version {picked}", "Replacing...",
                f"Now version {picked} in My Layouts, under Downloaded. "
                + ("Your changes you kept are in it." if merging else "The copy you had before was replaced."))

    def _update_button(self) -> None:
        text = self.action_words()[0]
        self._download_button.setText(text)
        self._download_button.setAccessibleDescription(
            ("Asks what to keep of your changes, then puts this version in. " if text.startswith("Merge") else "Replaces the copy you have in My Layouts with this version. ")
            + "It is not opened: open it from My Layouts"
            if self._downloaded_version is not None
            else "Downloads this layout into My Layouts, under Downloaded. It is not opened: open it from My Layouts"
        )

    def set_busy(self, busy: bool) -> None:
        """While it downloads the button waits. (The close button keeps the focus: a focused control that is switched off
        hands the focus to the sidebar, which would switch page.)"""
        if busy and self._download_button.hasFocus():
            self._close_button.setFocus()
        self._download_button.setEnabled(not busy)

    def refresh_avatar(self) -> None:
        if self._entry is not None:
            _show_avatar(self._avatar, self._entry.maker, 44)
            self._contributors.refresh()
            self._changelog_view.refresh()

    def _show_addons(self, entry: CatalogEntry) -> None:
        """The add-ons a layout uses: the icon and the name of each, like the Add-ons tab's tiles, with a small title over
        each kind (OCR Engines, Voice Engines, Translators) as on that tab."""
        self._clear(self._addons_box)
        self._addon_tiles = []
        # The kinds sit side by side; the tiles of one kind go down under its title.
        columns = QHBoxLayout()
        columns.setSpacing(12)
        for kind, title in addon_service.KIND_LABELS.items():
            wanted = [(key, name) for key, name in entry.addons if addon_kind(key) == kind]
            if not wanted:
                continue
            column = QVBoxLayout()
            column.setSpacing(6)
            heading = QLabel(title, self)
            heading.setStyleSheet("color: #000000; font-size: 12px; font-weight: bold; margin-top: 4px;")
            column.addWidget(heading)
            for key, name in wanted:
                tile = AddonUsedTile(key, name, self, None if self._editable else layout_catalog_service.addon_here(key))
                self._addon_tiles.append(tile)
                column.addWidget(tile)
            column.addStretch()
            columns.addLayout(column)
        columns.addStretch()
        self._addons_box.addLayout(columns)
        if not entry.addons:
            self._addons_box.addWidget(QLabel("This layout needs no add-ons.", self))
        elif not self._editable:
            legend = QLabel("Green border: you have it. Yellow border: not on this computer.", self)
            legend.setStyleSheet(f"{SECONDARY_TEXT_STYLE} font-size: 11px;")
            self._addons_box.addWidget(legend)
            self._add_missing_row(entry)
        if entry.addons and self._addons_tick is not None:
            self._addons_tick.setToolTip("Untick to share the layout without the add-on voices, OCR engines and translation it uses.")
        threading.Thread(target=self._fetch_addon_icons, args=([tile.key for tile in self._addon_tiles],), daemon=True).start()

    def _missing_voices(self, entry: CatalogEntry) -> list[str]:
        system = self._tts.system_voices() if self._tts is not None else []
        return [area.voice for area in entry.areas if area.voice and not layout_catalog_service.voice_here(area.voice, system)]

    def _add_missing_row(self, entry: CatalogEntry) -> None:
        """The button that gets what the layout needs and this computer does not have (shown only when something is missing)."""
        if self._preview or self._tts is None:
            return
        missing_addons = any(layout_catalog_service.addon_here(key) is False for key, _name in entry.addons)
        if not (missing_addons or self._missing_voices(entry)):
            return
        row = QHBoxLayout()
        self._fetch_button = QPushButton("Get Missing Add-ons...", self)
        self._fetch_button.setAutoDefault(False)
        self._fetch_button.setAccessibleDescription("Shows the add-ons and voices this layout needs and you do not have, and gets them after you agree")
        self._fetch_button.clicked.connect(self._on_get_missing)
        row.addWidget(self._fetch_button)
        self._fetch_bar = WaitBar(self, DOWNLOAD_BAR_SIZE, DOWNLOAD_BAR_FILLED)
        self._fetch_bar.hide()
        row.addWidget(self._fetch_bar)
        self._fetch_note = QLabel("", self)
        self._fetch_note.setWordWrap(True)
        self._fetch_note.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        row.addWidget(self._fetch_note, 1)
        self._addons_box.addLayout(row)

    def _fetch_widgets_alive(self) -> bool:
        """Whether the button, bar and note of Get Missing Add-ons are still there: another layout may have been opened since, and its
        panel is made again from nothing (the old widgets are deleted)."""
        try:
            self._fetch_note.objectName()
            return True
        except (RuntimeError, AttributeError):
            return False

    def _on_get_missing(self) -> None:
        entry = self._entry
        if entry is None:
            return
        if self._fetching:
            if self._fetch_widgets_alive():
                self._fetch_note.setText("Still downloading for another layout. Try again when that is done.")
            return
        system = self._tts.system_voices() if self._tts is not None else []
        try:
            plan = missing_parts_service.plan_for(list(entry.addons), [area.voice for area in entry.areas], system)
        except (OSError, ValueError) as error:
            self._fetch_note.setText(f"Couldn't work out what is missing: {error}")
            return
        if not plan.anything:
            self._fetch_note.setText("Nothing is missing.")
            return
        lines = []
        if plan.can_fetch:
            lines.append("These will be downloaded:")
            lines += [f"  Add-on: {name}" for _id, name in plan.addons] + [f"  Voice: {label}" for label, _engine, _key in plan.voices]
            lines.append("")
            lines.append(f"About {layout_catalog_service.format_size(plan.size())} in all.")
        if plan.cannot:
            lines.append("These can't be downloaded here:")
            lines += [f"  {label}: {why}" for label, why in plan.cannot]
        box = QMessageBox(self)
        box.setWindowTitle("Get Missing Add-ons")
        box.setText(chr(10).join(lines))
        if plan.can_fetch:
            box.setStandardButtons(QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
            box.button(QMessageBox.StandardButton.Yes).setText("Download")
            box.button(QMessageBox.StandardButton.No).setText("Cancel")
        else:
            box.setStandardButtons(QMessageBox.StandardButton.Close)
        if box.exec() != QMessageBox.StandardButton.Yes or not plan.can_fetch:
            return
        self._fetching = True
        self._fetch_note.setFocus()  # The button is greyed out: the focus must stay on this page.
        self._fetch_button.setEnabled(False)
        self._fetch_bar.show()
        self._fetch_bar.set_busy(True)
        self._fetch_note.setStyleSheet(SECONDARY_TEXT_STYLE)
        self._fetch_note.setText("Downloading...")

        def work() -> None:
            try:
                problems = missing_parts_service.fetch(plan, lambda fraction, name: self._fetch_progress.emit(fraction, name), lambda: False)
            except Exception as error:  # noqa: BLE001 - whatever went wrong is said, not lost
                logging.warning("Getting the missing parts failed: %s", error)
                problems = [str(error)]
            try:
                self._fetch_done.emit(problems)
            except RuntimeError:
                pass  # The window was closed meanwhile.

        threading.Thread(target=work, daemon=True).start()

    def _on_fetch_progress(self, fraction: float, name: str) -> None:
        if name and self._fetch_widgets_alive():
            self._fetch_note.setText(f"Downloading {name} ({int(fraction * 100)}%)")

    def _on_fetch_done(self, problems: list) -> None:
        self._fetching = False
        if not self._fetch_widgets_alive():
            # Another layout was opened while this was downloading: what came is there all the same, so the lists are told.
            notify = getattr(self.window(), "notify_parts_fetched", None)
            if notify is not None and not problems:
                notify()
            return
        self._fetch_bar.set_busy(False)
        self._fetch_bar.hide()
        if problems:
            self._fetch_button.setEnabled(True)
            self._fetch_note.setStyleSheet(ERROR_TEXT_STYLE)
            self._fetch_note.setText("Not everything was downloaded:" + chr(10) + chr(10).join(problems))
            return
        self._fetch_note.setText("Done.")
        notify = getattr(self.window(), "notify_parts_fetched", None)
        if notify is not None:
            notify()  # The voice lists and the Add-ons tab show what is there now.
        QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self._fetch_note, "Missing add-ons and voices downloaded"))
        if self._entry is not None:
            entry = self._entry
            QTimer.singleShot(0, lambda: self.show_entry(entry))  # What is there now shows as it is.

    @staticmethod
    def _clear(layout) -> None:
        """Empties a layout, and the layouts in it."""
        while layout.count():
            item = layout.takeAt(0)
            if item.widget() is not None:
                _discard(item.widget())
            elif item.layout() is not None:
                LayoutPanel._clear(item.layout())

    def _fetch_addon_icons(self, keys: list[str]) -> None:
        wanted = [one for key in keys for one in (TRANSLATOR_PICTURES if key == "translator" else (key,))]
        for key in wanted:
            site = addon_icon_site(key)
            if site and not addon_icons.cached_path(key, site) and addon_icons.fetch(key, site):
                self._icon_ready.emit()

    def _refresh_addon_icons(self) -> None:
        for tile in self._addon_tiles:
            tile.refresh_icon()

    def _enlarge(self) -> None:
        if self._entry is not None:
            LayoutPreviewDialog(self._entry, self.window()).exec()

    def _show_text_rules(self) -> None:
        if self._entry is not None:
            TextRulesPreviewDialog(self._entry, self.window()).exec()

    def _on_download(self) -> None:
        if self._entry is not None:
            self.download_requested.emit(self._entry, int(self._version_pick.currentData() or self._entry.version))


class ReaderRow(QFrame):
    """Who reads the descriptions of layouts aloud, and how fast: a small box under the top line, at the right, shown and hidden by the
    Reader Settings button. The voice, and the speed (a short slider) at its right, in one row."""

    def __init__(self, parent: QWidget) -> None:
        super().__init__(parent)
        self.setObjectName("readerRow")
        self.setStyleSheet("QFrame#readerRow { background-color: #f5f7f9; border: 1px solid #dde1e6; border-radius: 6px; }")
        column = QVBoxLayout(self)
        column.setContentsMargins(12, 8, 12, 8)
        column.setSpacing(4)
        about = QLabel("Reads the descriptions of layouts aloud", self)
        about.setStyleSheet(f"{SECONDARY_TEXT_STYLE} font-size: 11px; background: transparent;")
        column.addWidget(about)
        row = QHBoxLayout()
        row.setSpacing(8)
        column.addLayout(row)
        voice_label = QLabel("Voice:", self)
        voice_label.setStyleSheet("font-weight: bold; background: transparent;")
        row.addWidget(voice_label)
        self.voice = VoiceComboBox(self)
        self.voice.setAccessibleName("Reader voice")
        self.voice.setAccessibleDescription("The voice that reads the descriptions of layouts aloud")
        self.voice.setMinimumWidth(120)
        row.addWidget(self.voice, 1)
        row.addSpacing(8)
        speed_label = QLabel("Speed:", self)
        speed_label.setStyleSheet("font-weight: bold; background: transparent;")
        row.addWidget(speed_label)
        self.speed = StepSlider(SPEED_MIN, SPEED_MAX, 10, 50, self, "%", "Reader speed")
        self.speed.setFixedWidth(120)
        row.addWidget(self.speed)
        self.hide()

    def fit_to(self, page_width: int) -> None:
        self.setFixedWidth(max(400, page_width // 3))


class LayoutBrowserPage(QWidget):
    updates_changed = Signal(int)  # How many of the layouts that were downloaded have a newer version shared.
    my_layouts_requested = Signal()  # The person wants the window with their layouts.
    merge_ready = Signal(object)  # A merge was picked: the program opens it, unsaved (a PendingMerge).
    _index_ready = Signal(object, str)
    _avatar_ready = Signal()
    _download_done = Signal(str, str)

    def __init__(
        self, parent: QWidget, layout_folder: Callable[[], str], current_layout: Callable[[], str | None], tts_service: TtsService,
        hotkey_service=None, quick_text: Callable[[], str] | None = None, search: QLineEdit | None = None,
    ) -> None:
        super().__init__(parent)
        self._quick_text = quick_text
        self._hotkey_service = hotkey_service  # Listens for the key pressed to be written into a description.
        self._layout_folder = layout_folder
        self._current_layout = current_layout
        self._entries: list[CatalogEntry] = []
        self._seen_before = layout_news_service.seen()  # The layouts shown last time (None: the browser was never looked at).
        self._shown_ids: list[str] = []
        self._done_words = ""  # What the panel says when the download that is running is done.
        self._newer: dict[str, int] = {}  # id of a downloaded layout that has a newer version -> the version downloaded.
        self._cards: list[LayoutCard] = []
        self._visible: list[LayoutCard] = []
        self._loaded_at = 0.0
        self._loading = False
        self._columns = 0
        self._card_width = 0
        self._search_count = 0

        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 4, 12, 12)
        layout.setSpacing(8)
        layout.addWidget(OfflineNote("No internet connection. The shared layouts can't be loaded or downloaded until you are online.", self))

        # The search box belongs to the page that holds this one (the Layout Browser tab).
        self._search = search if search is not None else QLineEdit(self)
        self._search.textChanged.connect(self._apply_search)
        # The controls of this view for the top row of that page: the kind of layout at the left of the search box, and at its right Refresh,
        # Submit and the Reader Settings button (who reads the descriptions aloud, and how fast: it shows a row under the top line, and hides it).
        self._category = QComboBox(self)
        self._category.setAccessibleName("Show layouts for")
        self._category.addItem("All Layouts", "")
        for category in layout_catalog_service.CATEGORIES:
            self._category.addItem(category, category)
        self._category.currentIndexChanged.connect(self._apply_search)
        self.category_box = self._category
        self._refresh_button = QPushButton("Refresh", self)
        self._refresh_button.setAccessibleDescription("Read the list of shared layouts again")
        self._refresh_button.clicked.connect(self._on_refresh)
        self.reader_button = QPushButton("Reader Settings", self)
        self.reader_button.setStyleSheet(ADD_BUTTON_STYLE + "QPushButton:checked { background-color: #0f3f78; border-color: #0f3f78; }")  # Darker while the row is open.
        self.reader_button.setToolTip("Choose the voice and the speed that read the descriptions of layouts aloud (the play buttons)")
        self.reader_button.setCheckable(True)
        self.reader_button.setAccessibleDescription("Shows or hides the voice and the speed that read the descriptions of layouts aloud")
        self.right_controls = QWidget(self)  # Refresh goes at the right of the search box.
        near = QHBoxLayout(self.right_controls)
        near.setContentsMargins(0, 0, 0, 0)
        near.setSpacing(10)
        near.addWidget(self._refresh_button)
        # Off every time the program starts (it is not remembered): hides the layouts that are downloaded already.
        self._hide_installed = QCheckBox("Hide Installed Layouts", self)
        self._hide_installed.setAccessibleDescription("Shows only the layouts you have not downloaded. It is off again the next time the program starts")
        self._hide_installed.toggled.connect(lambda _checked: self._apply_search())
        near.addWidget(self._hide_installed)
        # A bouncing bar right after Refresh is pressed, so the press is seen to do something even when the list comes back at once.
        self._refresh_bar = WaitBar(self.right_controls, DOWNLOAD_BAR_SIZE, DOWNLOAD_BAR_FILLED)
        keep_room = self._refresh_bar.sizePolicy()
        keep_room.setRetainSizeWhenHidden(True)  # Nothing beside it moves when it comes and goes.
        self._refresh_bar.setSizePolicy(keep_room)
        self._refresh_bar.hide()
        near.addWidget(self._refresh_bar)
        self._refresh_shown = QTimer(self)  # The shortest time the bar is up.
        self._refresh_shown.setSingleShot(True)
        self._refresh_shown.setInterval(REFRESH_BAR_MS)
        self._refresh_shown.timeout.connect(self._end_refresh_bar)
        self.far_controls = QWidget(self)  # Reader Settings goes at the far right of the row.
        far = QHBoxLayout(self.far_controls)
        far.setContentsMargins(0, 0, 0, 0)
        far.setSpacing(8)
        far.addWidget(self.reader_button)

        self._message = QLabel("", self)
        self._message.setWordWrap(True)
        self._message.setStyleSheet(SECONDARY_TEXT_STYLE)
        layout.addWidget(self._message)
        self._page_layout = layout

        self._scroll = QScrollArea(self)
        self._scroll.setFocusPolicy(Qt.FocusPolicy.NoFocus)  # The cards are the Tab stops, not the area they scroll in.
        self._scroll.setWidgetResizable(True)
        self._scroll.setFrameShape(QFrame.Shape.NoFrame)
        self._scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self._cards_widget = QWidget()
        self._grid = QGridLayout(self._cards_widget)
        self._grid.setContentsMargins(0, 0, 0, 0)
        self._grid.setSpacing(CARD_GAP)
        self._grid.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft)
        self._scroll.setWidget(self._cards_widget)
        layout.addWidget(self._scroll, 1)
        # While the list is read, this large line is in the middle of the page (and the cards wait).
        self._loading_label = QLabel(LOADING_WORDS, self)
        self._loading_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._loading_label.setStyleSheet("font-size: 20px; color: #5d6671;")
        self._loading_label.hide()
        layout.addWidget(self._loading_label, 1)

        # The voice and the speed that read the descriptions: a row under the top line, shown by the Reader Settings button (a toggle).
        self._reader_row = ReaderRow(self)
        layout.insertWidget(0, self._reader_row, 0, Qt.AlignmentFlag.AlignRight)
        self._reader_row.fit_to(self.width())
        self._reader_voice, self._reader_speed = self._reader_row.voice, self._reader_row.speed
        self._reader_speed.set_value(_reader_last["speed"])
        self._fill_reader_voices(tts_service)
        self._reader_voice.currentIndexChanged.connect(self._remember_reader)
        self._reader_speed.value_changed.connect(lambda _value: self._remember_reader())
        self.reader_button.toggled.connect(self._on_reader_toggled)
        self._panel = LayoutPanel(self, tts_service, self._reader_choice, quick_text=quick_text)
        self._panel.download_requested.connect(self._download)
        self._panel.my_layouts_requested.connect(self.my_layouts_requested)
        self._panel.closed.connect(self._return_focus)
        self._index_ready.connect(self._on_index)
        self._avatar_ready.connect(self._refresh_avatars)
        self._download_done.connect(self._on_downloaded)
        self._update_flow = UpdateFlow(self)
        self._update_flow.finished.connect(self._on_downloaded)
        self._update_flow.cancelled.connect(self._on_update_cancelled)
        self._update_flow.merge_ready.connect(self._on_merge_ready)
        self._search_announce = QTimer(self)
        self._search_announce.setSingleShot(True)
        self._search_announce.setInterval(600)
        self._search_announce.timeout.connect(self._announce_search)
        self._opened_card: LayoutCard | None = None
        self.focus_widget = self._search

    # -- the voice that reads the descriptions ----------------------------------------------------------

    def _fill_reader_voices(self, tts_service: TtsService) -> None:
        try:
            voices = tts_service.list_numbered_voices()
        except RuntimeError:
            voices = []  # No speech engine on this system.
        self._reader_voice.blockSignals(True)
        self._reader_voice.fill(voices)
        index = self._reader_voice.findData(_reader_last["voice"]) if _reader_last["voice"] else -1
        self._reader_voice.setCurrentIndex(max(index, 0) if self._reader_voice.count() else -1)
        self._reader_voice.blockSignals(False)
        self._reader_voice.setEnabled(self._reader_voice.count() > 0)

    def _on_reader_toggled(self, shown: bool) -> None:
        """The Reader Settings button shows or hides the box. While it is shown, a click anywhere outside it (or Escape) hides it again."""
        if not shown and self._reader_row.isAncestorOf(QApplication.focusWidget()):
            self.reader_button.setFocus()  # The focus goes to a control that stays, before the box with it is hidden.
        self._reader_row.setVisible(shown)
        if shown:
            QApplication.instance().installEventFilter(self)
        else:
            QApplication.instance().removeEventFilter(self)

    def _inside_reader(self, widget: QWidget) -> bool:
        """Whether a widget is the box, the button, or the list that the voice choice drops down (a window of its own)."""
        if widget.window().windowFlags() & Qt.WindowType.Popup and widget.window() is not self.window():
            return True
        while widget is not None:
            if widget is self._reader_row or widget is self.reader_button:
                return True
            widget = widget.parentWidget()
        return False

    def _pressed_on_reader(self, event) -> bool:
        """Whether a mouse press was on the box or the button. (A press the box does not use is passed on to the page behind it, which then
        sees it too: the place of the press tells.)"""
        point = event.globalPosition().toPoint()
        return any(widget.rect().contains(widget.mapFromGlobal(point)) for widget in (self._reader_row, self.reader_button))

    def eventFilter(self, watched, event) -> bool:
        if self._reader_row.isVisible() and isinstance(watched, QWidget):
            if event.type() == QEvent.Type.MouseButtonPress and not self._inside_reader(watched) and not self._pressed_on_reader(event):
                self.reader_button.setChecked(False)
            elif event.type() == QEvent.Type.KeyPress and event.key() == Qt.Key.Key_Escape and self._inside_reader(watched):
                self.reader_button.setChecked(False)
                return True
        return False

    def hideEvent(self, event) -> None:
        super().hideEvent(event)
        if self.reader_button.isChecked():
            self.reader_button.setChecked(False)  # Leaving the tab closes it.
        if self._shown_ids:
            layout_news_service.remember(self._shown_ids)  # What was on screen is not new the next time.
            self._seen_before = set(self._shown_ids) | (self._seen_before or set())

    def _remember_reader(self) -> None:
        _reader_last.update(voice=self._reader_voice.currentData(), speed=round(self._reader_speed.value()))

    def _reader_choice(self) -> tuple[str | None, int]:
        """The voice (None: the one in use) and the speed the descriptions are read with."""
        return self._reader_voice.currentData(), round(self._reader_speed.value())

    # -- loading the list ---------------------------------------------------------------------------

    def showEvent(self, event) -> None:
        super().showEvent(event)
        self.reload()

    def _on_refresh(self) -> None:
        self._refresh_bar.show()
        self._refresh_bar.set_busy(True)
        self._refresh_shown.start()
        self.reload(force=True)

    def _end_refresh_bar(self) -> None:
        """Takes the bar away once it has been up long enough and the list has been read."""
        if self._loading or self._refresh_shown.isActive():
            return
        self._refresh_bar.set_busy(False)
        self._refresh_bar.hide()

    def reload(self, force: bool = False) -> None:
        if self._loading or (not force and self._loaded_at and time.time() - self._loaded_at < REFRESH_AFTER_SECONDS):
            return
        self._loading = True
        self._show_message("")
        self._set_loading_shown(True)

        def work() -> None:
            try:
                entries = layout_catalog_service.load_index()
                # The real number of downloads, when there is a counter (the number in the list is the fallback).
                counts = download_counter.fetch_counts()
                per_version = download_counter.fetch_version_counts()
                entries = [
                    dataclasses.replace(
                        entry, downloads=counts.get(entry.id, entry.downloads),
                        version_downloads=_by_version(entry, counts.get(entry.id, entry.downloads), per_version.get(entry.id, {})),
                    )
                    for entry in entries
                ]
                self._index_ready.emit(entries, "")
            except OSError as error:
                self._index_ready.emit(None, f"Couldn't read the list of layouts{web.explain(error)}. Check your internet connection, then press Refresh.")

        threading.Thread(target=work, daemon=True).start()

    def _show_message(self, words: str, error: bool = False) -> None:
        """The line about the list. With no cards to show it is in the middle of the page, else above them."""
        alone = bool(words) and not self._visible
        self._message.setText(words)
        self._message.setStyleSheet(ERROR_TEXT_STYLE if error else SECONDARY_TEXT_STYLE)
        self._message.setAlignment(Qt.AlignmentFlag.AlignCenter if alone else Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        self._page_layout.setStretchFactor(self._message, 1 if alone else 0)
        self._scroll.setVisible(not alone and self._loading_label.isHidden())

    def _set_loading_shown(self, shown: bool) -> None:
        """The large "Loading..." line is shown in the middle of the page instead of the cards, or taken away."""
        self._loading_label.setVisible(shown)
        self._scroll.setVisible(not shown)
        if shown:
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self._loading_label, LOADING_WORDS))

    def _on_index(self, entries, error: str) -> None:
        self._loading = False
        self._set_loading_shown(False)
        self._end_refresh_bar()
        if entries is None:
            self._show_message(error, error=True)
            return
        self._loaded_at = time.time()
        self._entries = entries
        self._newer = {entry.id: have for _path, entry, have in layout_catalog_service.updates_for(entries)}
        self.updates_changed.emit(len(self._newer))
        for card in self._cards:
            card.deleteLater()
        self._cards = [LayoutCard(entry, self._cards_widget) for entry in entries]
        for card in self._cards:
            card.clicked.connect(lambda _checked=False, card=card: self._open(card))
        self._mark_cards()
        # New since the last visit: a tag on the card. They count as seen once the tab is left (see hideEvent).
        new = layout_news_service.new_among((entry.id for entry in entries), self._seen_before)
        for card in self._cards:
            card.mark_new(card.entry.id in new)
        self._shown_ids = [entry.id for entry in entries]
        # Every card is as tall as the tallest, so the rows are even.
        tallest = max((card.needed_height() for card in self._cards), default=0)
        for card in self._cards:
            card.setFixedHeight(tallest)
        self._columns = 0
        self._apply_search()
        self._fetch_avatars()

    def _mark_cards(self) -> None:
        """The cards of the layouts that are downloaded get a green outline and "Installed", and a yellow version when a newer one is shared."""
        for card in self._cards:
            have = layout_catalog_service.download_of(card.entry)
            card.mark_downloaded(have[1] if have else None)
        if self._hide_installed.isChecked():
            self._apply_search()  # A layout that was just downloaded goes away too.

    def _fetch_avatars(self) -> None:
        makers = sorted({login for entry in self._entries for login, _versions in entry.contributors()})

        def work() -> None:
            fetched = False
            for maker in makers:
                if addon_icons.cached_path(f"avatar-{maker.lower()}") is None:
                    fetched = bool(addon_icons.fetch(f"avatar-{maker.lower()}", f"https://github.com/{maker}")) or fetched
            if fetched:
                self._avatar_ready.emit()

        if makers:
            threading.Thread(target=work, daemon=True).start()

    def _refresh_avatars(self) -> None:
        for card in self._cards:
            card.refresh_avatar()
        self._panel.refresh_avatar()

    # -- the cards ------------------------------------------------------------------------------------

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._place_cards()
        self._panel.fit_to_page()
        self._reader_row.fit_to(self.width())

    def _apply_search(self) -> None:
        words = self._search.text().lower().split()
        wanted = self._category.currentData()
        hide_installed = self._hide_installed.isChecked()
        self._visible = [
            card for card in self._cards
            if (not wanted or card.entry.category == wanted)
            and not (hide_installed and getattr(card, "installed", False))
            and all(word in search_text(card.entry) for word in words)
        ]
        shown = {id(card) for card in self._visible}
        for card in self._cards:
            card.setVisible(id(card) in shown)
        self._search_count = len(self._visible)
        if not self._entries:
            self._show_message("No layouts have been shared yet.\nBe the first: pick one of your layouts in My Layouts and press Share This Layout.")
        elif not self._visible:
            self._show_message("Every layout is installed already." if self._hide_installed.isChecked() and not words and not wanted
                               else "No layouts match.")
        else:
            self._show_message("")
        self._columns = 0
        self._place_cards()
        if words and self.isVisible():
            self._search_announce.start()

    def _announce_search(self) -> None:
        if self._search.text().strip() and self.isVisible():
            text = f"{self._search_count} layouts found" if self._search_count != 1 else "1 layout found"
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, text))

    def _place_cards(self) -> None:
        """Puts the shown cards in rows, as many across as there is room for."""
        visible = self._visible
        width = self._scroll.viewport().width()
        columns = max(1, (width + CARD_GAP) // (CARD_MIN_WIDTH + CARD_GAP))
        card_width = max(CARD_MIN_WIDTH, min(CARD_WIDTH, (width + CARD_GAP) // columns - CARD_GAP))
        if columns == self._columns and self._grid.count() == len(visible) and card_width == self._card_width:
            return
        self._columns, self._card_width = columns, card_width
        while self._grid.count():
            self._grid.takeAt(0)
        for index, card in enumerate(visible):
            card.setFixedWidth(card_width)
            self._grid.addWidget(card, index // columns, index % columns)
        for column in range(max(columns, 6)):
            self._grid.setColumnStretch(column, 0)
        self._chain_tab_order()

    def _chain_tab_order(self) -> None:
        """Tab goes from the box that hides installed layouts to the first card, then card after card in the order they are shown.
        The cards are made after the rest of the window, so without this they come last in Tab's order (after every other control
        of the window), and a person using Tab never reaches them."""
        previous: QWidget = self._hide_installed
        for card in self._visible:
            QWidget.setTabOrder(previous, card)
            previous = card

    # -- opening one, downloading, sending one in -------------------------------------------------------

    def _open(self, card: LayoutCard) -> None:
        self._opened_card = card
        self._panel.show_entry(card.entry)
        have = layout_catalog_service.download_of(card.entry)
        self._panel.set_downloaded(have[1] if have else None)
        self._panel.slide_in()

    def _return_focus(self) -> None:
        """The panel closes: the focus goes back to the card it came from."""
        if self._opened_card is not None and self._opened_card.isVisible():
            self._opened_card.setFocus()
        else:
            self._search.setFocus()

    def _download(self, entry: CatalogEntry, version: int) -> None:
        self._panel.set_busy(True)
        _button, doing, self._done_words = self._panel.action_words()
        self._panel.set_status(doing)
        found = layout_catalog_service.download_of(entry)
        if found is not None and version != found[1]:
            self._update_flow.start(found[0], entry, found[1], version)  # Asks what to keep first when you changed it.
            return
        safe = re.sub(r"[^\w\- ]+", "_", entry.name).strip() or "layout"

        def work() -> None:
            try:
                os.makedirs(DOWNLOAD_FOLDER, exist_ok=True)
                path = layout_catalog_service.download_to_use(entry, os.path.join(DOWNLOAD_FOLDER, f"{safe}.json"), version=version)
                layout_library_service.discard_original(path)
                download_counter.report_download(entry.id, version)
            except OSError as error:
                logging.warning("Couldn't download the layout %s: %s", entry.name, error)
                self._download_done.emit("", f"Couldn't download it{web.explain(error)}: {error}")
                return
            self._download_done.emit(path, "")

        threading.Thread(target=work, daemon=True).start()

    def _on_merge_ready(self, pending) -> None:
        self._panel.set_busy(False)
        self._panel.set_status("")
        self.merge_ready.emit(pending)

    def update_applied(self) -> None:
        """A merged layout was saved: the panel and the cards show the new version."""
        self._panel.set_status("Saved as the new version. Find it in My Layouts, under Downloaded.")
        self._panel.show_downloaded_note(True)
        self._panel.refresh_downloaded()
        self._mark_cards()
        self._newer = {entry.id: have for _path, entry, have in layout_catalog_service.updates_for(self._entries)}
        self.updates_changed.emit(len(self._newer))
        self._apply_search()

    def _on_update_cancelled(self, _path: str) -> None:
        self._panel.set_busy(False)
        self._panel.set_status("")

    def _on_downloaded(self, path: str, error: str) -> None:
        self._panel.set_busy(False)
        if error:
            self._panel.set_status(error, error=True)
            return
        # It is only downloaded: it is opened from the My Layouts tab.
        self._panel.set_status(self._done_words)
        self._panel.show_downloaded_note(True)
        self._panel.refresh_downloaded()
        self._mark_cards()
        self._newer = {entry.id: have for _path, entry, have in layout_catalog_service.updates_for(self._entries)}
        self.updates_changed.emit(len(self._newer))
        self._apply_search()

"""Full Written Guide: a window of its own, with the sections of services/system/how_to_use_content.py on the left and the
paragraphs of the picked one on the right. Every paragraph has a play button that reads it out loud with the voice
and speed chosen at the top, and the search box narrows everything down to what matches. It is not a pop-up that
blocks the app: the main window can be used while it is open, to follow along. It only shows and asks; the speaking
goes through the same service every read uses."""
import html
import re
from collections.abc import Callable

from PySide6.QtCore import QBuffer, QByteArray, QEvent, QIODevice, QRectF, Qt, QTimer, Signal
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent, QColor, QIcon, QPainter, QPixmap
from PySide6.QtWidgets import (
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QScrollArea,
    QSplitter,
    QVBoxLayout,
    QWidget,
)

from services.system import how_to_use_content as content
from services.automation import read_service
from services.speech.tts_service import SPEED_DEFAULT, SPEED_MAX, SPEED_MIN, TtsService
from ui.constants import SECONDARY_TEXT_STYLE
from ui.hotkeys.hotkey_button import HotkeyButton, format_hotkey
from ui.widgets.play_icon import play_icon
from ui.widgets.step_slider import StepSlider
from ui.voices.voice_columns import VoiceComboBox

# How often it looks whether the voice has finished a paragraph, and how many looks in a row must find it quiet
# before it counts as finished (speech takes a moment to start after the play button is pressed).
CHECK_MS = 200
QUIET_LOOKS = 3
# Found words are marked like this, and the paragraph being read is tinted like this.
FOUND_STYLE = "background-color: #ffeb3b; color: #000000;"
READING_STYLE = "background-color: #e3eef9; border-radius: 4px; padding: 4px;"
NORMAL_STYLE = "background: transparent; padding: 4px;"
# The colour of a link to another part of the app (or of this window).
LINK_COLOR = "#1a5fb4"
# What was last chosen, kept while the program runs, so opening the window again starts as it was left.
_last_choice: dict = {"voice": None, "speed": SPEED_DEFAULT}


def stop_icon(color: str = "#2f2f2f") -> QIcon:
    """A small square, drawn rather than a text symbol (which a screen reader would read out)."""
    size = 16
    pixmap = QPixmap(size, size)
    pixmap.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pixmap)
    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(QColor(color))
    painter.drawRect(QRectF(3, 3, size - 6, size - 6))
    painter.end()
    return QIcon(pixmap)


def marked_html(text: str, words: list[str]) -> str:
    """The text as rich text with each of the words marked (the text itself is escaped, so it can't be taken for markup)."""
    if not words:
        return html.escape(text)
    pattern = re.compile("(" + "|".join(re.escape(word) for word in sorted(words, key=len, reverse=True)) + ")", re.IGNORECASE)
    parts = pattern.split(text)
    # Split with a group gives text, found, text, found ...
    return "".join(
        f'<span style="{FOUND_STYLE}">{html.escape(part)}</span>' if number % 2 else html.escape(part)
        for number, part in enumerate(parts)
    )


# The hotkey buttons as pictures, by what they say (a picture is made once for each).
_hotkey_pictures: dict[str, str] = {}


def hotkey_picture_html(hotkey: str | None) -> str:
    """A hotkey as the same button that shows it everywhere else in the app (the key caps in a button), as a small picture in
    the text. It is only a picture: pressing it does nothing. With no hotkey set it is the button as it looks then."""
    wanted = hotkey or content.NOT_SET
    if wanted not in _hotkey_pictures:
        button = HotkeyButton(wanted)
        button.set_hotkey(hotkey, content.NOT_SET.capitalize())
        button.resize(button.sizeHint())
        picture = button.grab()
        button.deleteLater()
        data = QByteArray()
        buffer = QBuffer(data)
        buffer.open(QIODevice.OpenModeFlag.WriteOnly)
        picture.save(buffer, "PNG")
        ratio = picture.devicePixelRatio() or 1.0
        width, height = round(picture.width() / ratio), round(picture.height() / ratio)
        _hotkey_pictures[wanted] = (
            f'<img src="data:image/png;base64,{bytes(data.toBase64()).decode("ascii")}" '
            f'width="{width}" height="{height}" style="vertical-align: middle;">'
        )
    return _hotkey_pictures[wanted]


def spoken_hotkey(hotkey: str | None) -> str | None:
    """A hotkey as a voice should say it: "CTRL plus F5", "NUMPAD plus" (a plus sign alone is not read out well)."""
    return format_hotkey(hotkey).replace("+", "plus") if hotkey else None


def paragraph_html(text: str, words: list[str], hotkey_now: Callable[[str], str | None]) -> str:
    """A paragraph as rich text: its words (the ones searched for marked), its links in blue, and each hotkey as it is set
    now, or marked in red when it is not set. A step of a list of steps ("1. ...") has its number in bold."""
    step = content.STEP_START.match(text)
    parts = [f"<b>{step.group(1)}.</b> "] if step else []
    for piece in content.pieces(text[step.end():] if step else text):
        if piece.kind == "text":
            parts.append(marked_html(piece.text, words))
        elif piece.kind == "hotkey":
            parts.append(hotkey_picture_html(hotkey_now(piece.text)))
        else:
            parts.append(
                f'<a href="{html.escape(piece.kind + ":" + piece.target, quote=True)}" style="color: {LINK_COLOR};">'
                f"{marked_html(piece.text, words)}</a>"
            )
    return "".join(parts)


class _Paragraph(QWidget):
    """One paragraph: a play button and the words."""

    def __init__(self, text: str, words: list[str], hotkey_now: Callable[[str], str | None], parent: QWidget) -> None:
        super().__init__(parent)
        self.text = text
        self._words = words
        self._hotkey_now = hotkey_now
        # A step of a list of steps ("1. ..."): the row is moved in a little, under the line that says what the steps are for.
        step = content.STEP_START.match(text)
        row = QHBoxLayout(self)
        row.setContentsMargins(24 if step else 0, 2, 0, 2)
        row.setSpacing(8)
        self.button = QPushButton(self)
        self.button.setIcon(play_icon())
        self.button.setFixedSize(36, 30)
        row.addWidget(self.button, 0, Qt.AlignmentFlag.AlignTop)
        self.label = QLabel(self)
        self.label.setTextFormat(Qt.TextFormat.RichText)
        self.label.setWordWrap(True)
        self.label.setStyleSheet(NORMAL_STYLE)
        # Links work with the mouse and with Tab and Enter; the text can be stepped through with Tab too.
        self.label.setTextInteractionFlags(Qt.TextInteractionFlag.TextBrowserInteraction)
        self.label.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        row.addWidget(self.label, 1)
        self.refresh()

    @property
    def spoken(self) -> str:
        """What the voice says: the words without the markup, with each hotkey as it is set now."""
        return content.plain_text(self.text, lambda name: spoken_hotkey(self._hotkey_now(name)))

    def refresh(self) -> None:
        """Writes the words again (a hotkey may have been set since)."""
        self.label.setText(paragraph_html(self.text, self._words, self._hotkey_now))
        spoken = self.spoken
        self.label.setAccessibleName(spoken)
        self.button.setAccessibleName(("Stop: " if self.button.property("playing") else "Listen to: ") + _short(spoken))

    def show_playing(self, playing: bool) -> None:
        self.button.setProperty("playing", playing)
        self.button.setIcon(stop_icon() if playing else play_icon())
        self.button.setAccessibleName(("Stop: " if playing else "Listen to: ") + _short(self.spoken))
        self.label.setStyleSheet(READING_STYLE if playing else NORMAL_STYLE)


def _short(text: str) -> str:
    return text if len(text) <= 60 else text[:57].rstrip() + "..."


class HowToUseWindow(QWidget):
    # The window was closed (so the button that opens it can be used again).
    closed = Signal()

    def __init__(
        self,
        tts_service: TtsService,
        hotkey_now: Callable[[str], str | None],
        open_tab: Callable[[str], None],
        parent: QWidget | None = None,
    ) -> None:
        """hotkey_now(name): the hotkey of that name as it is set now, in the form a hotkey button is given ("num +"), or None. open_tab(name): shows that tab in
        the main window (a link in the text was pressed)."""
        super().__init__(parent, Qt.WindowType.Window)
        self.tts_service = tts_service
        self._hotkey_now = hotkey_now
        self._open_tab = open_tab
        self.setWindowTitle("Full Written Guide")
        self.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose)
        self.resize(960, 680)
        self._words: list[str] = []
        self._matches: dict[int, content.Match] = {}
        self._section = 0
        self._paragraphs: list[_Paragraph] = []
        self._playing: int | None = None
        self._queue: list[int] = []
        self._quiet = 0

        layout = QVBoxLayout(self)
        layout.setContentsMargins(14, 12, 14, 12)
        layout.setSpacing(8)

        # On top over everything: which voice reads, and how fast.
        top = QHBoxLayout()
        top.addWidget(QLabel("Voice:", self))
        self._voice_combo = VoiceComboBox(self)
        self._voice_combo.setAccessibleName("Voice")
        self._voice_combo.setMinimumWidth(260)
        top.addWidget(self._voice_combo)
        top.addSpacing(16)
        top.addWidget(QLabel("Speed:", self))
        self._speed = StepSlider(SPEED_MIN, SPEED_MAX, 10, 50, self, "%", "Reading speed")
        self._speed.setMinimumWidth(220)
        self._speed.set_value(_last_choice["speed"])
        top.addWidget(self._speed)
        top.addStretch()
        layout.addLayout(top)

        self._search = QLineEdit(self)
        self._search.setPlaceholderText("Search how to use...")
        self._search.setAccessibleName("Search how to use")
        self._search.setAccessibleDescription("Show only the parts that have these words in them")
        self._search.setClearButtonEnabled(True)
        self._search.textChanged.connect(self._on_search_changed)
        layout.addWidget(self._search)
        self._result = QLabel("", self)
        self._result.setStyleSheet(SECONDARY_TEXT_STYLE)
        self._result.hide()
        layout.addWidget(self._result)
        self._no_voice = QLabel("No voice was found on this computer. Open Voice Manager to get one.", self)
        self._no_voice.setStyleSheet(SECONDARY_TEXT_STYLE)
        self._no_voice.hide()
        layout.addWidget(self._no_voice)

        split = QSplitter(Qt.Orientation.Horizontal, self)
        self._sections = QListWidget(split)
        self._sections.setAccessibleName("Sections")
        self._sections.currentRowChanged.connect(self._on_section_picked)
        self._scroll = QScrollArea(split)
        self._scroll.setWidgetResizable(True)
        self._scroll.setFrameShape(QScrollArea.Shape.NoFrame)
        self._body = QWidget(self._scroll)
        self._body_layout = QVBoxLayout(self._body)
        self._body_layout.setContentsMargins(8, 4, 8, 4)
        self._body_layout.setSpacing(4)
        self._body_layout.setAlignment(Qt.AlignmentFlag.AlignTop)
        self._scroll.setWidget(self._body)
        split.setStretchFactor(0, 0)
        split.setStretchFactor(1, 1)
        split.setSizes([220, 700])
        layout.addWidget(split, 1)

        bottom = QHBoxLayout()
        self._listen_section = QPushButton("Listen to This Section", self)
        self._listen_section.setIcon(play_icon())
        self._listen_section.setAccessibleDescription("Read every paragraph of this section out loud, one after the other")
        self._listen_section.clicked.connect(self._on_listen_section)
        bottom.addWidget(self._listen_section)
        self._stop_button = QPushButton("Stop", self)
        self._stop_button.setIcon(stop_icon())
        self._stop_button.clicked.connect(self._stop)
        bottom.addWidget(self._stop_button)
        bottom.addStretch()
        close = QPushButton("Close", self)
        close.clicked.connect(self.close)
        bottom.addWidget(close)
        layout.addLayout(bottom)

        self._timer = QTimer(self)
        self._timer.setInterval(CHECK_MS)
        self._timer.timeout.connect(self._check)
        # Said to screen readers a moment after the typing stops, not at every key.
        self._announce_timer = QTimer(self)
        self._announce_timer.setSingleShot(True)
        self._announce_timer.setInterval(600)
        self._announce_timer.timeout.connect(self._announce_result)

        self._fill_voices()
        self._fill_sections()
        self._sections.setCurrentRow(0)
        self.first_focus_widget = self._search

    # -- the voice ---------------------------------------------------------------------------------

    def _fill_voices(self) -> None:
        try:
            voices = self.tts_service.list_numbered_voices()
        except RuntimeError:
            voices = []  # No speech engine on this system.
        self._voice_combo.blockSignals(True)
        self._voice_combo.fill(voices)
        index = self._voice_combo.findData(_last_choice["voice"]) if _last_choice["voice"] else -1
        self._voice_combo.setCurrentIndex(max(index, 0) if self._voice_combo.count() else -1)
        self._voice_combo.blockSignals(False)
        has_voice = self._voice_combo.count() > 0
        self._voice_combo.setEnabled(has_voice)
        self._no_voice.setVisible(not has_voice)

    def _has_voice(self) -> bool:
        return self._voice_combo.currentData() is not None

    # -- the sections and the search -----------------------------------------------------------------

    def _fill_sections(self) -> None:
        """The list on the left: every section, or while searching only the ones with something found."""
        wanted = self._sections.currentItem().data(Qt.ItemDataRole.UserRole) if self._sections.currentItem() else self._section
        self._sections.blockSignals(True)
        self._sections.clear()
        for number, section in enumerate(content.SECTIONS):
            if self._words and number not in self._matches:
                continue
            title = f"{section.title} ({len(self._matches[number].paragraphs)})" if self._words else section.title
            item = QListWidgetItem(title)
            item.setData(Qt.ItemDataRole.UserRole, number)
            self._sections.addItem(item)
        row = next((r for r in range(self._sections.count()) if self._sections.item(r).data(Qt.ItemDataRole.UserRole) == wanted), 0)
        self._sections.setCurrentRow(row if self._sections.count() else -1)
        self._sections.blockSignals(False)
        self._show_picked()

    def _on_section_picked(self, _row: int) -> None:
        self._show_picked()

    def _show_picked(self) -> None:
        item = self._sections.currentItem()
        self._stop()
        self._clear_paragraphs()
        if item is None:
            self._listen_section.setEnabled(False)
            return
        self._section = item.data(Qt.ItemDataRole.UserRole)
        section = content.SECTIONS[self._section]
        wanted = self._matches[self._section].paragraphs if self._words else range(len(section.paragraphs))
        heading = QLabel(section.title, self._body)
        heading.setStyleSheet("font-size: 17px; font-weight: bold; padding: 4px;")
        heading.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        heading.setAccessibleName(f"Section: {section.title}")
        self._body_layout.addWidget(heading)
        self._heading = heading
        for index in wanted:
            paragraph = _Paragraph(section.paragraphs[index], self._words, self._hotkey_now, self._body)
            paragraph.label.linkActivated.connect(self._on_link)
            number = len(self._paragraphs)
            paragraph.button.clicked.connect(lambda _checked=False, number=number: self._on_play(number))
            self._paragraphs.append(paragraph)
            self._body_layout.addWidget(paragraph)
        self._update_buttons()
        self._scroll.verticalScrollBar().setValue(0)

    def _clear_paragraphs(self) -> None:
        for paragraph in self._paragraphs:
            paragraph.setParent(None)
            paragraph.deleteLater()
        self._paragraphs = []
        heading = getattr(self, "_heading", None)
        if heading is not None:
            heading.setParent(None)
            heading.deleteLater()
            self._heading = None

    def _on_search_changed(self, text: str) -> None:
        self._words = content.words_of(text)
        self._matches = {match.section: match for match in content.search(text)} if self._words else {}
        if self._words:
            count = sum(len(match.paragraphs) for match in self._matches.values())
            if count:
                self._result.setText(f"{count} {'match' if count == 1 else 'matches'} in {len(self._matches)} {'section' if len(self._matches) == 1 else 'sections'}")
            else:
                self._result.setText("Nothing found. Try other words.")
            self._result.show()
            self._announce_timer.start()
        else:
            self._result.hide()
        self._fill_sections()

    def _announce_result(self) -> None:
        if self._words:
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, self._result.text()))

    # -- links and hotkeys -------------------------------------------------------------------------

    def _on_link(self, href: str) -> None:
        """A link in the text: another tab of the main window, or another section of this window."""
        kind, _, target = href.partition(":")
        if kind == "show":
            self._open_tab(href)  # The main window shows the control the link is about.
            return
        if kind == "tab":
            self._open_tab(target)
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, f"The {target} tab is shown in the main window"))
            return
        number = next((i for i, section in enumerate(content.SECTIONS) if section.title == target), None)
        if number is None:
            return
        if self._words and number not in self._matches:
            self._search.clear()  # The section is not among the search results: the search is dropped so it can be shown.
        for row in range(self._sections.count()):
            if self._sections.item(row).data(Qt.ItemDataRole.UserRole) == number:
                self._sections.setCurrentRow(row)
                break

    def changeEvent(self, event) -> None:
        """Coming back to this window (after setting a hotkey in the main window, say): the hotkeys in the text are looked at again."""
        super().changeEvent(event)
        if event.type() == QEvent.Type.ActivationChange and self.isActiveWindow():
            for paragraph in self._paragraphs:
                paragraph.refresh()

    # -- listening ---------------------------------------------------------------------------------

    def _update_buttons(self) -> None:
        can = self._has_voice() and bool(self._paragraphs)
        for paragraph in self._paragraphs:
            paragraph.button.setEnabled(self._has_voice())
        self._listen_section.setEnabled(can)
        self._stop_button.setEnabled(self._playing is not None)

    def _speak(self, number: int) -> None:
        paragraph = self._paragraphs[number]
        voice = self._voice_combo.currentData()
        speed = round(self._speed.value())
        _last_choice.update(voice=voice, speed=speed)
        self._set_playing(number)
        read_service.speak_text(self.tts_service, paragraph.spoken, voice, speed=speed)
        self._quiet = 0
        self._timer.start()

    def _set_playing(self, number: int | None) -> None:
        if self._playing is not None and self._playing < len(self._paragraphs):
            self._paragraphs[self._playing].show_playing(False)
        self._playing = number
        if number is not None:
            self._paragraphs[number].show_playing(True)
            self._scroll.ensureWidgetVisible(self._paragraphs[number])
        self._stop_button.setEnabled(number is not None)

    def _on_play(self, number: int) -> None:
        """A play button: reads that paragraph; pressed while it is being read, it stops."""
        if not self._has_voice():
            return
        if self._playing == number:
            self._stop()
            return
        self._queue = []
        self._speak(number)

    def _on_listen_section(self) -> None:
        if not (self._has_voice() and self._paragraphs):
            return
        self._queue = list(range(1, len(self._paragraphs)))
        self._speak(0)

    def _stop(self) -> None:
        self._timer.stop()
        self._queue = []
        if self._playing is not None:
            read_service.stop_reading(self.tts_service)
        self._set_playing(None)

    def _check(self) -> None:
        """Goes on to the next paragraph of a section once the voice has been quiet for a moment."""
        if self._playing is None:
            self._timer.stop()
            return
        try:
            busy = self.tts_service.is_speaking() or self.tts_service.is_generating()
        except RuntimeError:
            busy = False
        self._quiet = 0 if busy else self._quiet + 1
        if self._quiet < QUIET_LOOKS:
            return
        if self._queue:
            self._speak(self._queue.pop(0))
        else:
            self._timer.stop()
            self._set_playing(None)

    def closeEvent(self, event) -> None:
        self._stop()
        _last_choice.update(voice=self._voice_combo.currentData(), speed=round(self._speed.value()))
        super().closeEvent(event)
        self.closed.emit()

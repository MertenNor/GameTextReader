"""How voices are shown wherever they're listed (the Voice Manager lists and every
voice dropdown): a number, the kind of voice, then its details in columns that
line up. A voice's number is fixed by its place among all the installed voices, so
the same voice has the same number everywhere.

The text a voice is shown as is only for looking at: what's saved and spoken with
is the voice's name, kept with each item (see fill_voice_combo)."""
from PySide6.QtCore import QRect, QSize, Qt
from PySide6.QtGui import QColor, QFontMetrics, QPalette
from PySide6.QtWidgets import QApplication, QComboBox, QStyle, QStyledItemDelegate, QStyleOptionViewItem, QWidget

from services.speech import kokoro_service, online_voices, piper_service
from services.speech.voice_library_service import voice_library

WINDOWS, PIPER, KOKORO, GOOGLE, CUSTOM = "windows", "piper", "kokoro", "google", "custom"
# What kind of voice each is, where they're mixed. Each online engine (Google, OpenAI, Azure, ElevenLabs)
# is a kind of its own, named by its id.
KIND_NAMES = {
    WINDOWS: "Windows", PIPER: "Piper", KOKORO: "Kokoro", CUSTOM: "Custom",
    **{engine_id: engine.LABEL for engine_id, engine in online_voices.ENGINES.items()},
}


def is_online_group(group: str) -> bool:
    """Whether a kind of voice speaks over the internet."""
    return group in online_voices.ENGINES
# Windows voice names all start like this, which a Windows voice's kind already says.
WINDOWS_NAME_PREFIX = "Microsoft "
# An item's text with its columns split by tab characters, for ColumnsDelegate to draw.
COLUMNS_ROLE = Qt.ItemDataRole.UserRole + 2
# True on an item for a voice whose add-on is gone: drawn grey.
MISSING_ROLE = Qt.ItemDataRole.UserRole + 3


def group_of(voice: str) -> str:
    if any(custom.label == voice for custom in voice_library.custom_voices):
        return CUSTOM
    if voice.startswith(kokoro_service.VOICE_PREFIX):
        return KOKORO
    online = online_voices.engine_for_label(voice)
    if online is not None:
        return online.ID
    return PIPER if voice.startswith(piper_service.VOICE_PREFIX) else WINDOWS


# Said wherever Read Speed is set, for a voice that has this limit.
SPEED_LIMIT_NOTE = "Windows and Kokoro voices stop getting faster at 200%."


def has_speed_limit(voice: str | None) -> bool:
    """Whether the voice can't read faster than 200%: a Windows or Kokoro voice, or a
    custom voice made from a Windows one. None (no voice picked) doesn't."""
    if not voice:
        return False
    custom = voice_library.custom_by_label(voice)
    if custom is not None:
        return custom.engine in (WINDOWS, "kokoro")
    return group_of(voice) in (WINDOWS, KOKORO)


def windows_columns(voice: str) -> list[str]:
    """A Windows voice's name split into parts: "Microsoft David Desktop - English
    (United States)" is ["David", "United States", "Type: Desktop"]. "(Natural)" is
    left out, and so is the language, which the country already tells. A name that
    doesn't follow that pattern is kept whole."""
    name, separator, language = voice.removeprefix(WINDOWS_NAME_PREFIX).replace("(Natural)", "").partition(" - ")
    name = " ".join(name.split())
    if not separator:
        return [name]
    country = language[language.index("(") + 1 : language.rindex(")")] if "(" in language and ")" in language else language
    first, _, kind = name.partition(" ")
    return [first, country.strip(), f"Type: {kind}"] if kind else [first, country.strip()]


def tab_parts(group: str, voice: str) -> list[str]:
    """The voice's details, one part per column, without its number and kind. The first is the name, or the name
    the user gave the voice."""
    parts = _own_parts(group, voice)
    given = voice_library.given_name(voice)
    return [given, *parts[1:]] if given else parts


def _own_parts(group: str, voice: str) -> list[str]:
    if group == WINDOWS:
        return windows_columns(voice)
    if group == CUSTOM:
        custom = next(made for made in voice_library.custom_voices if made.label == voice)
        if custom.engine == "windows":
            name, country, *_ = windows_columns(custom.base)
            return [custom.name, country if len(windows_columns(custom.base)) > 1 else "", f"Based on: {name}"]
        if custom.engine == "kokoro":
            if custom.mix_file:
                country = kokoro_service.columns_for_key(custom.language + "f_")[1]
                return [custom.name, country, "Imported mix"]
            name, country, _ = kokoro_service.columns_for_key(custom.base)
            if custom.blend_with and custom.blend > 0:
                other = kokoro_service.columns_for_key(custom.blend_with)[0]
                return [custom.name, country, f"Mix of: {name} and {other}"]
            return [custom.name, country, f"Based on: {name}"]
        online = online_voices.ENGINES.get(custom.engine)
        if online is not None:
            name, country, kind = online.columns_for_key(custom.base)
            return [custom.name, country, f"Based on: {name} ({kind.removeprefix('Type: ')})"]
        name, country, quality = piper_service.columns_for_key(custom.base)
        return [custom.name, country, f"Based on: {name} ({quality.removeprefix('Quality: ')})"]
    if group == KOKORO:
        key = kokoro_service.key_for_label(voice)
        return list(kokoro_service.columns_for_key(key)) if key else [voice.removeprefix(kokoro_service.VOICE_PREFIX)]
    if is_online_group(group):
        engine = online_voices.ENGINES[group]
        key = engine.key_for_label(voice)
        return list(engine.columns_for_key(key)) if key else [voice.removeprefix(engine.VOICE_PREFIX)]
    for key in piper_service.installed_keys():
        if piper_service.label_for_key(key) == voice:
            return list(piper_service.columns_for_key(key))
    return [voice.removeprefix(piper_service.VOICE_PREFIX)]


# The parts a voice is shown with in the dropdowns and in My Voices, in order, and which of them are shown.
FORMAT_PARTS = ("system", "name", "language", "type")
_shown_parts = set(FORMAT_PARTS)
# Whether each voice starts with its number.
_show_numbers = True


def set_voice_format(parts: list[str]) -> None:
    """Which parts of a voice are shown (the name is always one, so a voice can be told from the next)."""
    global _shown_parts
    _shown_parts = (set(parts) & set(FORMAT_PARTS)) | {"name"}


def voice_format() -> list[str]:
    return [part for part in FORMAT_PARTS if part in _shown_parts]


def set_voice_numbers(shown: bool) -> None:
    global _show_numbers
    _show_numbers = shown


def voice_numbers() -> bool:
    return _show_numbers


def numbered(number: int, parts: list[str]) -> list[str]:
    """The voice's columns: its number (when numbers are shown) and then its parts."""
    return [f"{number}.", *parts] if _show_numbers else list(parts)


def full_text(number: int, voice: str) -> str:
    """Everything about the voice on one line, whatever parts are shown: for the pop-up over it."""
    return f"{number}. " + ", ".join([KIND_NAMES[group_of(voice)], *tab_parts_of(voice)])


def tab_parts_of(voice: str) -> list[str]:
    group = group_of(voice)
    parts = tab_parts(group, voice)
    return [*parts[:-1], "Type: Custom"] if group == CUSTOM else parts


def parts_with_kind(voice: str) -> list[str]:
    """The voice's kind and details for a list that mixes kinds, the parts the format asks for. A custom voice's
    last part says just that it's custom, where its own tab says what it's based on."""
    group = group_of(voice)
    parts = tab_parts(group, voice)
    if group == CUSTOM:
        parts = [*parts[:-1], "Type: Custom"]
    everything = [KIND_NAMES[group], *parts]
    return [
        part for position, part in enumerate(everything)
        if position >= len(FORMAT_PARTS) or FORMAT_PARTS[position] in _shown_parts
    ]


def fill_voice_combo(combo: QComboBox, numbered_voices: list[tuple[int, str]], delegate: "ColumnsDelegate") -> None:
    """Replace the combo box's items with the voices, each with its number and details.
    The item's text reads as one line; its data is the voice's name. The caller keeps
    the selection and blocks signals as needed."""
    combo.clear()
    texts = []
    for number, voice in numbered_voices:
        parts = parts_with_kind(voice)
        columns = "\t".join(numbered(number, parts))
        combo.addItem((f"{number}. " if _show_numbers else "") + ", ".join(parts), voice)
        combo.setItemData(combo.count() - 1, columns, COLUMNS_ROLE)
        combo.setItemData(combo.count() - 1, full_text(number, voice), Qt.ItemDataRole.ToolTipRole)
        texts.append(columns)
    delegate.set_columns(texts, combo.fontMetrics())


class VoiceComboBox(QComboBox):
    """A dropdown of voices, listed in columns and wide enough to show all of them. Its
    popup list is set up when it's first opened and not before: Qt makes a combo box's
    popup a real window of its own as soon as it's asked for, which is slow, and most
    of these are never opened (every area row has one)."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.columns_delegate = ColumnsDelegate(self)
        self._popup_ready = False

    def fill(self, numbered_voices: list[tuple[int, str]]) -> None:
        """Replace the voices. The caller keeps the selection and blocks signals as needed."""
        fill_voice_combo(self, numbered_voices, self.columns_delegate)
        self._popup_ready = False

    def showPopup(self) -> None:
        if not self._popup_ready:
            self.view().setItemDelegate(self.columns_delegate)
            # Room for every column in full, and a scrollbar.
            self.view().setMinimumWidth(self.columns_delegate.natural_width() + 30)
            self._popup_ready = True
        super().showPopup()


class KeepTextColorDelegate(QStyledItemDelegate):
    """Draws items as usual, except a selected item's text stays the colour it is when
    it isn't selected (Qt would make it white) in every voice list."""

    def initStyleOption(self, option, index) -> None:
        super().initStyleOption(option, index)
        for group in (QPalette.ColorGroup.Active, QPalette.ColorGroup.Inactive, QPalette.ColorGroup.Disabled):
            option.palette.setColor(
                group, QPalette.ColorRole.HighlightedText, option.palette.color(group, QPalette.ColorRole.Text)
            )


class ColumnsDelegate(KeepTextColorDelegate):
    """Draws a list item's text in columns, split at tab characters, so the parts of
    every item line up under each other. The columns always fit the list's width:
    the gaps between them shrink first, then the longest parts are cut short with "...".
    An item's COLUMNS_ROLE text is used when it has one, otherwise its own text.
    """

    GAP = 12
    MIN_GAP = 6
    # After the first column, the voice's number: it sits close to the name.
    NUMBER_GAP = 4
    PADDING = 6

    def __init__(self, parent: QWidget, always_numbered: bool = False) -> None:
        """always_numbered: the list shows numbers whatever the voice format says."""
        super().__init__(parent)
        self.always_numbered = always_numbered
        # How wide the widest part in each column is.
        self._text_widths: list[int] = []

    def set_columns(self, texts: list[str], metrics: QFontMetrics) -> None:
        rows = [text.split("\t") for text in texts]
        count = max((len(parts) for parts in rows), default=0)
        self._text_widths = [
            max(metrics.horizontalAdvance(parts[column]) for parts in rows if column < len(parts))
            for column in range(count)
        ]

    def natural_width(self) -> int:
        """How wide a list needs to be to show every column in full."""
        gaps = max(len(self._text_widths) - 1, 0)
        return sum(self._text_widths) + self._number_gap() + self.GAP * max(gaps - 1, 0) + self.PADDING * 2

    def _number_gap(self) -> int:
        return self.NUMBER_GAP if _show_numbers or self.always_numbered else self.GAP

    def _layout(self, available: int) -> list[tuple[int, int]]:
        """Each column's (left edge, text width) within `available` pixels."""
        widths = self._text_widths
        count = len(widths)
        if count == 0:
            return []
        gaps = count - 1
        gap = self.GAP
        spare = available - sum(widths) - self._number_gap()
        if gaps and spare < gaps * gap:
            gap = max(self.MIN_GAP, spare // gaps)
        shown = list(widths)
        room = available - self._number_gap() - widths[0] - gap * (gaps - 1) if gaps else 0
        if gaps and sum(widths[1:]) > room > 0:
            scale = room / sum(widths[1:])
            shown[1:] = [int(width * scale) for width in widths[1:]]
        left = 0
        placed = []
        for column, width in enumerate(shown):
            placed.append((left, width))
            left += width + (self._number_gap() if column == 0 else gap)
        return placed

    def sizeHint(self, option, index) -> QSize:
        size = super().sizeHint(option, index)
        size.setWidth(sum(self._text_widths) + self.PADDING)
        return size

    def paint(self, painter, option, index) -> None:
        item = QStyleOptionViewItem(option)
        self.initStyleOption(item, index)
        text = index.data(COLUMNS_ROLE) or item.text
        item.text = ""
        widget = item.widget
        # The background and the selection, without the text.
        (widget.style() if widget else QApplication.style()).drawControl(
            QStyle.ControlElement.CE_ItemViewItem, item, painter, widget
        )
        painter.save()
        painter.setPen(QColor("#8a8a8a") if index.data(MISSING_ROLE) else item.palette.text().color())
        painter.setFont(item.font)
        metrics = QFontMetrics(item.font)
        origin = item.rect.left() + self.PADDING
        columns = self._layout(item.rect.width() - self.PADDING * 2)
        for (left, width), part in zip(columns, text.split("\t")):
            painter.drawText(
                QRect(origin + left, item.rect.top(), width, item.rect.height()),
                Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
                metrics.elidedText(part, Qt.TextElideMode.ElideRight, width),
            )
        painter.restore()

"""The list of what is in a layout, with a tick before each part, for the Submit window: the maker unticks what should not be sent
(a box that belongs to a second screen, a combo that is only for them, the Text Replacement rules...) and sends the same layout without
it, so there is no need to make a second layout. It lists the Read Areas, the automations (combos, Detection Areas, starting with a
program), the Text Rules and the rest (translation, add-ons, voices) one after the other, each under a title that opens and closes.

It only shows the layout and says what is ticked (a LeaveOut, see services/layouts/leave_out_service.py): taking the parts out of the
layout is done there."""
import base64
import html

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QPixmap
from PySide6.QtWidgets import QCheckBox, QHBoxLayout, QLabel, QVBoxLayout, QWidget

from services.layouts import description_markup, layout_catalog_service
from services.layouts.leave_out_service import LeaveOut
from ui.constants import SECONDARY_TEXT_STYLE
from ui.widgets.fold_section import FoldSection
from ui.hotkeys.hotkey_button import HotkeyCaps
from ui.layouts.layout_areas_table import UNSET_HOTKEY_STYLE

def _thumbnail(picture_data: str) -> QPixmap | None:
    """A small picture from a Detection Area's picture (kept in the layout as text), or None when it can't be read."""
    try:
        data = base64.b64decode(picture_data, validate=True)
    except (ValueError, TypeError):
        return None
    pixmap = QPixmap()
    if not pixmap.loadFromData(data):
        return None
    return pixmap.scaledToHeight(16, Qt.TransformationMode.SmoothTransformation)  # A small preview, half of what it is in the Automations tab.


class _ClickLabel(QLabel):
    """The words after a tick: pressing them ticks or unticks it, like the words of a tick box."""

    def __init__(self, text: str, parent: QWidget, tick: QCheckBox) -> None:
        super().__init__(text, parent)
        self._tick = tick
        self.setWordWrap(True)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, False)

    def mouseReleaseEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton and self.rect().contains(event.position().toPoint()):
            self._tick.toggle()
        super().mouseReleaseEvent(event)


class SharePartsPanel(QWidget):
    changed = Signal()  # A tick was changed.

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._column = QVBoxLayout(self)
        self._column.setContentsMargins(0, 0, 0, 0)
        self._column.setSpacing(2)
        self._ticks: dict[tuple, QCheckBox] = {}  # The tick of each part, by what the part is: ("area", name), ("rules", "text_filters")...
        self._folds: list[tuple[FoldSection, list[tuple]]] = []  # Each section with the parts in it.
        self._sections: dict[str, FoldSection] = {}  # The sections of the layout shown now, by what they are.
        self._section_notes: dict[str, QLabel] = {}
        self._has_rules = False

    # -- what is ticked ----------------------------------------------------------------------------------------

    def leave(self) -> LeaveOut:
        """What is not ticked: the parts to leave out of what is sent."""
        out = {key for key, tick in self._ticks.items() if not tick.isChecked()}
        return LeaveOut(
            text_replacement=("rules", "text_replacement") in out, text_filters=("rules", "text_filters") in out,
            combos={key[1] for key in out if key[0] == "combo"}, detections={key[1] for key in out if key[0] == "detection"},
            auto_monitor=("monitor",) in out, translation=("translation",) in out, addons=("addons",) in out,
            voices=("voices",) in out, areas={key[1] for key in out if key[0] == "area"},
        )

    def set_leave(self, leave: LeaveOut) -> None:
        """Ticks everything except what a LeaveOut leaves out (a draft that is opened)."""
        out = {("rules", "text_replacement")} if leave.text_replacement else set()
        out |= {("rules", "text_filters")} if leave.text_filters else set()
        out |= {("combo", name) for name in leave.combos} | {("detection", name) for name in leave.detections}
        out |= {("area", name) for name in leave.areas}
        out |= {key for key, flag in ((("monitor",), leave.auto_monitor), (("translation",), leave.translation),
                                      (("addons",), leave.addons), (("voices",), leave.voices)) if flag}
        for key, tick in self._ticks.items():
            tick.blockSignals(True)
            tick.setChecked(key not in out)
            tick.blockSignals(False)
        self._update_counts()
        self.changed.emit()

    def sharing_rules(self) -> bool:
        """Whether the layout has Text Rules and at least one of them is ticked."""
        return any(tick.isChecked() for key, tick in self._ticks.items() if key[0] == "rules")

    def has_rules(self) -> bool:
        return self._has_rules

    # -- showing the layout --------------------------------------------------------------------------------------

    def set_layout(self, data: dict | None, keep: bool = False) -> None:
        """Lists what the layout holds. keep: it was read again, so a part that was unticked stays unticked, and a part that is new is
        ticked."""
        unticked = {key for key, tick in self._ticks.items() if not tick.isChecked()} if keep else set()
        while self._column.count():
            widget = self._column.takeAt(0).widget()
            if widget is not None:
                widget.hide()
                widget.setParent(None)
                widget.deleteLater()
        self._ticks = {}
        self._folds = []
        self._sections = {}
        self._section_notes = {}
        self._has_rules = False
        if data is None:
            return
        summary = layout_catalog_service.summarize(data)
        automations = data.get("automations") or {}

        # Read Areas
        keys = []
        fold = self._section("Read Areas", "areas")
        for area in summary["areas"]:
            keys.append(self._tick(fold, ("area", area["name"]), f"{area['name']}  ({area['kind']})", area.get("hotkey") or None, shown_hotkey=True))
        self._finish(fold, keys)

        # Automations
        keys = []
        fold = self._section("Automations", "automations")
        combos = [combo for combo in automations.get("area_combos", []) if isinstance(combo, dict)]
        spots = [spot for spot in automations.get("detection_areas", []) if isinstance(spot, dict)]
        if combos:
            self._title(fold, "Combos")
            for combo in combos:
                hotkey = description_markup.english_hotkey(combo["hotkey"]) if combo.get("hotkey") else None
                keys.append(self._tick(fold, ("combo", str(combo.get("name", ""))), f"{combo.get('name', '')}  (Combo)", hotkey, shown_hotkey=True))
        if spots:
            self._title(fold, "Detection Areas")
            for spot in spots:
                keys.append(self._tick(fold, ("detection", str(spot.get("name", ""))), str(spot.get("name", "")), picture=spot.get("picture")))
        program = str(automations.get("auto_monitor_program") or "") if automations.get("auto_monitor") else ""
        if program:
            self._title(fold, "Starts with a program")
            keys.append(self._tick(fold, ("monitor",), "Start monitoring when the program runs"))
            note = QLabel(f"<b>{html.escape(program)}</b>. Only the file name is shared.", fold.content)
            note.setTextFormat(Qt.TextFormat.RichText)
            note.setWordWrap(True)
            note.setStyleSheet(SECONDARY_TEXT_STYLE)
            fold.body.addWidget(note)
        self._finish(fold, keys)

        # Text Rules
        keys = []
        fold = self._section("Text Rules", "text_rules")
        for line in summary["text_rules"]:
            name = "text_replacement" if line.startswith("Text Replacement") else "text_filters"
            keys.append(self._tick(fold, ("rules", name), line))
        self._has_rules = bool(keys)
        self._finish(fold, keys)

        # The rest
        keys = []
        fold = self._section("Translation and Add-ons", "translation")
        if summary["translations"]:
            keys.append(self._tick(fold, ("translation",), "Translation: which areas translate, and the languages"))
        if summary["addons"]:
            keys.append(self._tick(fold, ("addons",), "Add-ons: the OCR engines and voices the areas use, and translation"))
        # The voice of each area is not here: it goes with the layout (see the voice under each area in the Layout Browser).
        self._finish(fold, keys)

        for key in unticked:
            if key in self._ticks:
                self._ticks[key].blockSignals(True)
                self._ticks[key].setChecked(False)
                self._ticks[key].blockSignals(False)
        self._update_counts()

    def set_notes(self, notes: dict[str, str]) -> None:
        """A line (rich text) at the top of a part, for what the reviewer is told about it. `notes`: by the part ("areas", "automations",
        "text_rules", "translation"); a part that is not in it has none."""
        for ident, fold in self._sections.items():
            words = notes.get(ident, "")
            label = self._section_notes.get(ident)
            if words and label is None:
                label = QLabel("", fold.content)
                label.setWordWrap(True)
                label.setTextFormat(Qt.TextFormat.RichText)
                fold.body.insertWidget(0, label)
                self._section_notes[ident] = label
            if label is not None:
                label.setText(words)
                label.setVisible(bool(words))

    def _finish(self, fold: FoldSection, keys: list[tuple]) -> None:
        """A part the layout has nothing of is not shown at all (there is nothing to pick in it)."""
        if keys:
            self._folds.append((fold, keys))
            return
        self._sections.pop(getattr(fold, "ident", ""), None)
        self._column.removeWidget(fold)
        fold.hide()
        fold.setParent(None)
        fold.deleteLater()

    def _section(self, title: str, ident: str) -> FoldSection:
        fold = FoldSection(title, self)
        fold.ident = ident  # What the part is, for the notes (see set_notes).
        self._sections[ident] = fold
        fold.button.setChecked(True)  # Open, so all of it is seen.
        self._column.addWidget(fold)
        return fold

    def _title(self, fold: FoldSection, text: str) -> None:
        label = QLabel(text, fold.content)
        label.setStyleSheet("font-weight: bold; color: #333333; margin-top: 4px;")
        fold.body.addWidget(label)

    def _tick(self, fold: FoldSection, key: tuple, text: str, hotkey: str | None = None, shown_hotkey: bool = False, picture: str | None = None) -> tuple:
        """A line with a tick and the words after it. The words wrap, so a long line does not make the whole list wider. shown_hotkey: the
        line is of something that has a hotkey: it is drawn as key caps after the words, or "Hotkey not set" when there is none."""
        row = QWidget(fold.content)
        line = QHBoxLayout(row)
        line.setContentsMargins(0, 0, 0, 0)
        line.setSpacing(4)
        tick = QCheckBox(row)
        tick.setChecked(True)
        tick.setAccessibleName(f"Send: {text}" + (f", {description_markup.spoken(hotkey)}" if hotkey else ", hotkey not set" if shown_hotkey else ""))
        tick.toggled.connect(self._on_toggled)
        line.addWidget(tick, 0, Qt.AlignmentFlag.AlignTop)
        words = _ClickLabel(text, row, tick)
        line.addWidget(words, 1)
        # A Detection Area's picture (what it watches for, kept in the layout) is shown small beside it.
        thumbnail = _thumbnail(picture) if picture else None
        if thumbnail is not None:
            shown = QLabel(row)
            shown.setPixmap(thumbnail)
            shown.setToolTip("What this Detection Area looks for. It is sent with the layout.")
            shown.setAccessibleName(f"What {text} looks for")
            shown.setStyleSheet("border: 1px solid #9aa1a9; background: #ffffff;")
            line.addWidget(shown, 0, Qt.AlignmentFlag.AlignTop)
        # A hotkey is always shown as key caps, like the hotkey buttons everywhere in the program.
        if hotkey:
            line.addWidget(HotkeyCaps(hotkey, row), 0, Qt.AlignmentFlag.AlignTop)
        elif shown_hotkey:
            unset = QLabel("Hotkey not set", row)
            unset.setStyleSheet(UNSET_HOTKEY_STYLE)
            line.addWidget(unset, 0, Qt.AlignmentFlag.AlignTop)
        fold.body.addWidget(row)
        self._ticks[key] = tick
        return key

    def _on_toggled(self, _checked: bool) -> None:
        self._update_counts()
        self.changed.emit()

    def _update_counts(self) -> None:
        """Each title says how many of its parts are ticked."""
        for fold, keys in self._folds:
            fold.set_count(f"{sum(1 for key in keys if self._ticks[key].isChecked())} of {len(keys)}" if keys else None)

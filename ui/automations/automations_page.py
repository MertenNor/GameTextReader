"""The Automations tab: this layout's Detection Areas (see detection_areas_section.py) and Area Combos (one hotkey
reads several things in order). A list of them on the left, and the one that is picked, with all its settings, on
the right. The page edits the combos in Automations and starts them; running them step by step happens in
automation_service.ComboRunner."""
import copy
import re
import time
from collections.abc import Callable

from PIL import Image
from PySide6.QtCore import Qt, QTimer, QVariantAnimation, Signal
from PySide6.QtGui import QFont, QFontMetrics, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QGraphicsOpacityEffect,
    QFrame,
    QHBoxLayout,
    QLabel,
    QMenu,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

from services.automation.automation_service import (
    KIND_TIMER,
    WAIT_MS_MAX,
    AreaCombo,
    Automations,
    ComboRunner,
    ComboStep,
)
from services.hotkeys.hotkey_service import HotkeyService
from ui.hotkeys.action_hotkey import ActionHotkey
from ui.automations.automation_card_parts import fill_target_combo, make_group, show_switch
from ui.constants import START_BUTTON_STYLE, ADD_BUTTON_STYLE, GREEN_BUTTON_STYLE, TOP_BUTTONS_GAP, TILE_LIST_WIDTH, CARD_MARGINS, CARD_NAME, DANGER_BUTTON_STYLE, ERROR_COLOR, SECONDARY_TEXT_STYLE, card_style
from ui.widgets.delete_mode_look import strike_tile
from ui.automations.detection_areas_section import DetectionAreasSection, _DetectionWidget
from ui.hotkeys.hotkey_button import HotkeyButton
from ui.read_areas.area_row_base import ROW_HOTKEY_LABEL
from ui.widgets.locked_notice import DisabledCover
from ui.widgets.popup_text import bold
from ui.widgets.rename import CardHeader, InlineName, ask_copy_name
from ui.widgets.separators import build_section_header
from ui.widgets.slide_panel import SLIDE_MS, SlidePanel
from ui.widgets.wait_bar import WaitBar

MISSING_SUFFIX = " (Not Found)"
# A timer line starts at this long, and Undo remembers this many changes.
DEFAULT_TIMER_MS = 1000
HISTORY_LIMIT = 100
# The list of detection areas and combos on the left is this wide.
LIST_WIDTH = TILE_LIST_WIDTH
DELETE_LABEL = "Delete..."
# When the person is taken to a setting, each step waits this long, so it can be followed.
GUIDE_PAUSE_MS = 250
# What "Repeat every" starts at when it is ticked for the first time.
DEFAULT_REPEAT_SECONDS = 10
# How long a short message under the top buttons stays.
MESSAGE_MS = 2500
# The title over each part of the list, as tall as the one in the Read Areas list (less the gap between tiles).
LIST_HEADER_HEIGHT = 28
TILE_NAME = "autoTile"
TILE_STYLE = (
    f"#{TILE_NAME} {{ background-color: #ffffff; border: 1px solid #b9c7d6; border-radius: 6px; text-align: left; }}"
    f"#{TILE_NAME}:hover {{ background-color: #f5f9fd; }}"
    f"#{TILE_NAME}:checked {{ background-color: #eef4fb; border: 2px solid #1a5fb4; }}"
    f"#{TILE_NAME}:focus {{ border: 2px solid #000000; }}"
    # While it is running (a combo that runs, a detection area that fired and what it started): it looks pressed in.
    f'#{TILE_NAME}[active="true"] {{ background-color: #cfdae8; border: 2px solid #6b7f99; }}'
)


class AutomationsPage(QWidget):
    triggered = Signal()  # A combo started, or a Detection Area fired (the tab blinks).

    def __init__(
        self,
        automations: Automations,
        hotkey_service: HotkeyService,
        area_names: Callable[[], list[str]],
        read_area: Callable[[str, Callable[[], None]], bool],
        is_speaking: Callable[[], bool],
        capture: Callable[[tuple[int, int, int, int]], Image.Image],
        has_text: Callable[[Image.Image], bool],
        capture_area: Callable[[str], object | None],
        read_picture: Callable[[str, object, Callable[[], None]], bool],
        parent: QWidget | None = None,
    ) -> None:
        """area_names(): every area's name, for the step lists.
        capture_area(name) / read_picture(name, picture, on_done): capture an area ahead and read that picture
        later (see ComboRunner), for combos that capture all areas at once.
        read_area(name, on_done): read the area by that name (see
        ComboRunner's run_target); False if there's none.
        capture / has_text: for Detection Areas (see DetectionMonitor)."""
        super().__init__(parent)
        self.automations = automations
        self._hotkey_service = hotkey_service
        self._area_names = area_names
        self._read_area = read_area
        self._is_speaking = is_speaking
        self._combo_widgets: list[_ComboWidget] = []
        self.runner = ComboRunner(
            schedule=lambda delay_ms, fn: QTimer.singleShot(delay_ms, fn),
            is_speaking=is_speaking,
            run_target=self._run_target,
            on_progress=self._on_progress,
            capture_picture=capture_area,
            read_picture=read_picture,
        )

        # The settings of the picked detection area or combo, one page of this stack for each (page 0 says there is
        # none yet).
        self._stack = QStackedWidget(self)
        placeholder = QLabel("Add a detection area or an area combo with the buttons above.", self._stack)
        placeholder.setAlignment(Qt.AlignmentFlag.AlignCenter)
        placeholder.setStyleSheet(SECONDARY_TEXT_STYLE)
        self._stack.addWidget(placeholder)
        self._tiles: list[_Tile] = []
        self._list_pending = False
        # When each repeating combo runs next (by id), while monitoring is on.
        self._repeat_next: dict[int, float] = {}

        # The page shows "Loading..." the first time it is opened, and its real content (the slow part to show) a
        # moment later: the tab switches at once, and the wait is seen.
        page_layout = QVBoxLayout(self)
        page_layout.setContentsMargins(0, 0, 0, 0)
        self._body = QWidget(self)
        self._body.hide()
        page_layout.addWidget(self._body)
        self._loading = QLabel("Loading Automations...", self)
        self._loading.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._loading.setStyleSheet("font-size: 16px; font-weight: bold; color: #555555;")
        self._loading.setAccessibleName("Loading Automations")
        page_layout.addWidget(self._loading)
        self._revealed = False
        outer = QVBoxLayout(self._body)
        outer.setContentsMargins(20, 20, 20, 20)
        outer.setSpacing(0)

        self.detections = DetectionAreasSection(
            automations,
            hotkey_service,
            target_names=self.target_names,
            run_target=self._run_target,
            capture=capture,
            has_text=has_text,
            card_stack=self._stack,
            parent=self,
        )
        self.detections.list_changed.connect(self._list_changed_soon)
        self.detections.fired.connect(self._on_detection_fired)
        self.detections.fire_done.connect(self._on_detection_done)
        self.detections.structure_changed.connect(self._list_changed_soon)

        self._add_combo_button = QPushButton("+ Add Area Combo", self)
        self._add_combo_button.setAccessibleDescription(
            "Add a combo: one hotkey that triggers several areas in order"
        )
        self._add_combo_button.clicked.connect(self._on_add_combo)
        # The two buttons look like the two at the top of Read Areas.
        self.detections.add_button.setStyleSheet(ADD_BUTTON_STYLE)
        self._add_combo_button.setStyleSheet(GREEN_BUTTON_STYLE)
        top = QHBoxLayout()
        top.setSpacing(10)
        top.addWidget(self.detections.add_button)
        top.addWidget(self._add_combo_button)
        top.addStretch()
        # Starts or stops every detection area (each one also has a button of its own in the list), right beside the
        # words about how many are watched.
        monitor_column = QVBoxLayout()
        monitor_column.setSpacing(2)
        monitor_column.addWidget(self.detections.monitor_button)
        self.detections.status_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        monitor_column.addWidget(self.detections.status_label)
        top.addLayout(monitor_column)
        self._settings_button = QPushButton("Automations Settings", self)
        self._settings_button.setAccessibleDescription("Open the settings of Automations in a window over this page")
        self._settings_button.clicked.connect(self._toggle_settings)
        top.addWidget(self._settings_button)
        # Delete...: tick the detection areas and combos to delete, then press it again (like on Read Areas).
        self._delete_mode = False
        self._delete_look_on = False  # Whether the tiles and buttons were last drawn for picking what to delete.
        self._ticked: set[int] = set()  # The cards ticked for deleting (by id).
        self._cancel_delete_button = QPushButton("Cancel", self)
        self._cancel_delete_button.setAccessibleDescription("Stop picking what to delete, without deleting anything")
        self._cancel_delete_button.clicked.connect(self._exit_delete_mode)
        self._cancel_delete_button.hide()
        self._delete_button = QPushButton(DELETE_LABEL, self)
        self._delete_button.setAccessibleDescription(
            "Pick detection areas and combos in the list to delete them. Check the ones to delete, then press this again"
        )
        self._delete_button.clicked.connect(self._on_delete_clicked)
        top.addWidget(self._delete_button)
        top.addWidget(self._cancel_delete_button)
        escape = QShortcut(QKeySequence(Qt.Key.Key_Escape), self)
        escape.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
        escape.activated.connect(self._exit_delete_mode)
        outer.addLayout(top)
        # The same space under the buttons as on Read Areas. A short message shows in it for a moment.
        self._message_label = QLabel(self)
        self._message_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._message_label.setAccessibleName("Message")
        self._message_label.setStyleSheet("color: #7a5c00; font-weight: bold;")
        self._message_label.setFixedHeight(
            TOP_BUTTONS_GAP // 2 - 6 + self.fontMetrics().height() + 2 + TOP_BUTTONS_GAP // 2 - 6
        )
        self._message_serial = 0
        outer.addWidget(self._message_label)
        self.detections.message.connect(self._show_message)
        self.detections.watch_changed.connect(self._update_watch_buttons)
        self.detections.match_changed.connect(self._update_watch_buttons)
        # The settings of Automations are in a window that rises from the bottom of the page.
        self._settings_window = _SettingsWindow(self.detections, self)
        self._settings_window.closed.connect(self._on_settings_closed)
        self.first_focus_widget = self.detections.first_focus_widget

        body = QHBoxLayout()
        body.setSpacing(16)
        list_scroll = QScrollArea(self)
        list_scroll.setWidgetResizable(True)
        list_scroll.setFrameShape(QFrame.Shape.NoFrame)
        list_scroll.setFixedWidth(LIST_WIDTH)
        list_body = QWidget()
        self._list_layout = QVBoxLayout(list_body)
        self._list_layout.setContentsMargins(0, 0, 0, 0)
        self._list_layout.setSpacing(10)
        self._list_layout.setAlignment(Qt.AlignmentFlag.AlignTop)
        list_scroll.setWidget(list_body)
        body.addWidget(list_scroll)
        detail_scroll = QScrollArea(self)
        detail_scroll.setWidgetResizable(True)
        detail_scroll.setFrameShape(QFrame.Shape.NoFrame)
        detail_scroll.setWidget(self._stack)
        body.addWidget(detail_scroll, 1)
        outer.addLayout(body, 1)

        # Which tiles look pressed: a combo while it runs, a detection area from when it fires until what it started is done and the voice
        # has stopped (at least a moment, so it is seen). id of the detection area -> [when it fired, whether its target is done].
        self._fired: dict[int, list] = {}
        self._active_timer = QTimer(self)
        self._active_timer.setInterval(200)
        self._active_timer.timeout.connect(self._refresh_active)
        self._active_timer.start()
        self._repeat_timer = QTimer(self)
        self._repeat_timer.setInterval(1000)
        self._repeat_timer.timeout.connect(self._repeat_tick)
        self._repeat_timer.start()

    # -- the settings window -------------------------------------------------------

    def _show_message(self, text: str) -> None:
        """Says something under the top buttons for 2.5 seconds."""
        self._message_serial += 1
        serial = self._message_serial
        self._message_label.setText(text)
        QTimer.singleShot(MESSAGE_MS, lambda: self._clear_message(serial))

    def _clear_message(self, serial: int) -> None:
        if serial == self._message_serial:  # A newer message has its own time.
            self._message_label.setText("")

    def show_program_setting(self) -> None:
        """Takes the person to the program to start monitoring with, in steps (the same short waits as when Settings glides to Updates):
        the page is shown, then the settings window slides up, then the program's line is lit and the keyboard is on its button."""
        def open_settings() -> None:
            if not self._settings_window.isVisible():
                self._settings_window.slide_in()
            QTimer.singleShot(SLIDE_MS + GUIDE_PAUSE_MS, self.detections.focus_program_setting)

        QTimer.singleShot(GUIDE_PAUSE_MS, open_settings)

    def _toggle_settings(self) -> None:
        if self._settings_window.isVisible():
            self._settings_window.slide_out()
        else:
            self._settings_window.slide_in()

    def _on_settings_closed(self) -> None:
        self._settings_button.setFocus()

    def showEvent(self, event) -> None:
        super().showEvent(event)
        if not self._revealed:
            self._revealed = True
            QTimer.singleShot(0, self._reveal)

    def _reveal(self) -> None:
        """The first time the page is shown: "Loading..." is drawn first, then the real content takes its place."""
        self._loading.repaint()
        self._body.show()
        self._loading.hide()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        if hasattr(self, "_settings_window"):
            self._settings_window.fit_to_page()

    def _update_watch_buttons(self) -> None:
        """A detection area started or stopped being monitored: the buttons in the list follow."""
        for tile in self._tiles:
            tile.show_watching()

    # -- the list on the left ------------------------------------------------------

    def _list_changed_soon(self) -> None:
        """Something the list shows changed: builds it again once things have settled."""
        if not self._list_pending:
            self._list_pending = True
            QTimer.singleShot(0, self._rebuild_list)

    def _rebuild_list(self) -> None:
        """The list on the left, in order. A tile that shows the same words as before is kept as it is (making a tile
        is the slow part), so a change to one item only makes that one again."""
        self._list_pending = False
        picked = self._stack.currentWidget() if self._stack.currentIndex() > 0 else None
        cards = [(widget, False) for widget in self.detections._widgets] + [(widget, True) for widget in self._combo_widgets]
        old_tiles = {id(tile.card): tile for tile in self._tiles}
        kept: dict[int, _Tile] = {}
        for card, _is_combo in cards:
            tile = old_tiles.get(id(card))
            if tile is not None and tile.signature == _tile_texts(card):
                kept[id(card)] = tile
        for tile in self._tiles:
            if id(tile.card) not in kept:
                tile.release()
                tile.setParent(None)
                tile.deleteLater()
        self._tiles = []
        while self._list_layout.count():
            widget = self._list_layout.takeAt(0).widget()
            if widget is not None and widget not in kept.values():
                widget.setParent(None)
                widget.deleteLater()
        for heading, wanted in (("Detection Areas", False), ("Area Combos", True)):
            if not any(is_combo == wanted for _card, is_combo in cards):
                continue  # Nothing under it, so no heading.
            header = build_section_header(heading, self, list_style=True)
            header.setFixedHeight(LIST_HEADER_HEIGHT)
            self._list_layout.addWidget(header)
            for card, is_combo in cards:
                if is_combo == wanted:
                    tile = kept.get(id(card))
                    if tile is None:
                        tile = _Tile(card, self)
                        tile.clicked.connect(lambda _checked=False, card=card: self._on_tile_clicked(card))
                        tile.delete_checkbox.setChecked(id(card) in self._ticked)
                    self._tiles.append(tile)
                    self._list_layout.addWidget(tile)
        if picked is None or self._stack.indexOf(picked) < 1:
            picked = cards[0][0] if cards else None
        self._pick(picked)
        self._apply_delete_mode()  # A list built again while ticking keeps its ticks and its greying.

    def _on_tile_clicked(self, card: QWidget) -> None:
        if self._delete_mode:
            # Picking what to delete: a click on a tile ticks or unticks it, and what is shown stays as it is.
            tile = next(tile for tile in self._tiles if tile.card is card)
            tile.delete_checkbox.toggle()
            self._pick(self._stack.currentWidget() if self._stack.currentIndex() > 0 else None)
            return
        self._pick(card)

    # -- deleting detection areas and combos ------------------------------------------------

    def _on_ticked(self, card: QWidget, ticked: bool) -> None:
        (self._ticked.add if ticked else self._ticked.discard)(id(card))
        self._update_delete_button()

    def _on_delete_clicked(self) -> None:
        if not self._delete_mode:
            self._delete_mode = True
            self._ticked.clear()
            self._cancel_delete_button.show()
            self._apply_delete_mode()
            if self._tiles:
                self._tiles[0].delete_checkbox.setFocus(Qt.FocusReason.OtherFocusReason)
            return
        doomed = [tile.card for tile in self._tiles if id(tile.card) in self._ticked]
        if not doomed:
            return
        names = "\n".join(f"  {card.combo.name if isinstance(card, _ComboWidget) else card.detection.name}" for card in doomed)
        which = "this one" if len(doomed) == 1 else f"these {len(doomed)}"
        answer = QMessageBox.question(
            self,
            "Delete",
            f"Delete {which}?\n{names}\n\nThis can't be undone.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        for card in doomed:
            if isinstance(card, _ComboWidget):
                self.delete_combo(card, ask=False)
            else:
                self.detections.delete(card, ask=False)
        self._exit_delete_mode()

    def _exit_delete_mode(self) -> None:
        if not self._delete_mode:
            return
        self._delete_mode = False
        self._ticked.clear()
        self._cancel_delete_button.hide()
        for tile in self._tiles:
            tile.delete_checkbox.setChecked(False)
        self._apply_delete_mode()
        self._delete_button.setFocus(Qt.FocusReason.OtherFocusReason)

    def _apply_delete_mode(self) -> None:
        """While picking what to delete, only the ticks and the buttons for deleting work: the rest is greyed out."""
        on = self._delete_mode
        was_on = self._delete_look_on
        self._delete_look_on = on
        if on or was_on:
            for button in (self.detections.add_button, self._add_combo_button, self.detections.monitor_button, self._settings_button):
                button.setEnabled(not on)
            self._stack.setEnabled(not on)
        for tile in self._tiles:
            if on or was_on:
                tile.set_delete_mode(on)  # (Tiles built just now are already in the normal state.)
        self._update_delete_button()

    def _update_delete_button(self) -> None:
        if not self._delete_mode:
            self._delete_button.setText(DELETE_LABEL)
            self._delete_button.setStyleSheet("")
            self._delete_button.setEnabled(True)
            return
        count = len(self._ticked)
        # Red only once it really deletes.
        self._delete_button.setStyleSheet(DANGER_BUTTON_STYLE)
        self._delete_button.setText(f"Delete Selected ({count})")
        self._delete_button.setEnabled(count > 0)

    def _pick(self, card: QWidget | None) -> None:
        if card is None:
            self._stack.setCurrentIndex(0)
        else:
            self._stack.setCurrentWidget(card)
        for tile in self._tiles:
            tile.setChecked(tile.card is card)

    def refresh(self) -> None:
        """Rebuild from automations (e.g. after loading a layout)."""
        self.runner.stop_all()
        for widget in self._combo_widgets:
            widget.discard()
        self._combo_widgets = []
        for combo in self.automations.combos:
            self._add_combo_widget(combo)
        self.detections.refresh()
        self._stack.setCurrentIndex(0)
        self._rebuild_list()

    def refresh_targets(self) -> None:
        """The areas changed: update every list of what to read."""
        for widget in self._combo_widgets:
            widget.refresh_targets()
        self.detections.refresh_targets()

    def target_names(self, exclude: object = None) -> list[str]:
        """Everything a step or detection area can read, except exclude
        (itself)."""
        own = [item for item in self.automations.combos + self.automations.detections if item is not exclude]
        return self._area_names() + [item.name for item in own]

    def stop_all(self) -> None:
        """Stop running combos (Stop Reading). Monitoring keeps going."""
        self.runner.stop_all()

    # -- running -------------------------------------------------------------

    def _on_detection_fired(self, detection) -> None:
        self._fired[id(detection)] = [time.monotonic(), 0.0, False]  # when it fired, when its target was done, whether a voice was heard since
        self.triggered.emit()

    def _on_detection_done(self, detection) -> None:
        if id(detection) in self._fired:
            self._fired[id(detection)][1] = time.monotonic()

    def _refresh_active(self) -> None:
        """Every moment: the tiles of what is running look pressed, and go back to normal when it is done, stopped or cancelled."""
        now = time.monotonic()
        speaking = self._is_speaking()
        for key, entry in list(self._fired.items()):
            started, done_at, heard = entry
            if done_at and speaking:
                entry[2] = True
            # Done, and the voice that was started has been heard and is over; or no voice came (it has not started a few moments
            # after the target was done: there was nothing to say).
            if done_at and now - started > 0.5 and ((heard and not speaking) or (not heard and not speaking and now - done_at > 4.0)):
                del self._fired[key]
        for tile in self._tiles:
            card = tile.card
            if isinstance(card, _ComboWidget):
                active = self.runner.is_running(card.combo)
            else:
                active = id(card.detection) in self._fired
            tile.set_active(active)

    def _run_target(self, name: str, on_done: Callable[[], None]) -> bool:
        combo = next((combo for combo in self.automations.combos if combo.name == name), None)
        if combo is not None:
            # Already running (or empty): nothing new starts, move on.
            if not self.runner.start(combo, on_finished=on_done):
                on_done()
            else:
                self.triggered.emit()
            return True
        detection = next((d for d in self.automations.detections if d.name == name), None)
        if detection is not None:
            # Fires (reads its own target) only if its picture is there now.
            self.detections.check_now(detection)
            on_done()
            return True
        return self._read_area(name, on_done)

    def _on_progress(self, combo: AreaCombo, text: str) -> None:
        for widget in self._combo_widgets:
            if widget.combo is combo:
                widget.show_status(text)

    # -- adding and deleting --------------------------------------------------

    def _on_add_combo(self) -> None:
        combo = AreaCombo(self.automations.next_combo_name())
        combo.steps.append(ComboStep(target=""))  # Nothing chosen yet: its list says "Select...".
        self.automations.combos.append(combo)
        widget = self._add_combo_widget(combo)
        self.refresh_targets()  # Others can now pick this one.
        self._stack.setCurrentWidget(widget)
        widget.hotkey.button.setFocus()

    def duplicate_combo(self, widget: "_ComboWidget") -> None:
        """A copy of a combo with the next free name (and no hotkey: it would be taken)."""
        taken = {item.name for item in self.automations.combos} | {item.name for item in self.automations.detections}
        taken |= set(self._area_names())
        name = ask_copy_name(self, "Duplicate Combo", self.automations.next_combo_name(), taken)
        if name is None:
            return
        combo = copy.deepcopy(widget.combo)
        combo.name = name
        combo.hotkey = None
        self.automations.combos.append(combo)
        new = self._add_combo_widget(combo)
        self.refresh_targets()
        self._stack.setCurrentWidget(new)

    def _add_combo_widget(self, combo: AreaCombo) -> "_ComboWidget":
        widget = _ComboWidget(combo, self, self._stack)
        self._combo_widgets.append(widget)
        self._stack.addWidget(widget)
        self._color_combos()
        self.update_tab_order()
        return widget

    def _color_combos(self) -> None:
        style = card_style()
        for widget in self._combo_widgets:
            if widget.styleSheet() != style:  # (See DetectionAreasSection._color_widgets.)
                widget.setStyleSheet(style)

    def delete_combo(self, widget: "_ComboWidget", ask: bool = True) -> None:
        """ask: False when the caller already asked (deleting several at once)."""
        if ask:
            answer = QMessageBox.question(
                self, "Delete Combo", f"Delete {widget.combo.name}?\nThis can't be undone.",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, QMessageBox.StandardButton.No,
            )
            if answer != QMessageBox.StandardButton.Yes:
                return
        self.runner.stop(widget.combo)
        self.automations.combos.remove(widget.combo)
        self._combo_widgets.remove(widget)
        widget.discard()
        self._color_combos()
        self.refresh_targets()
        self.update_tab_order()
        self._add_combo_button.setFocus()

    def update_tab_order(self) -> None:
        """A combo was added, or its steps changed: the list shows its step count, so it is built again."""
        self._list_changed_soon()

    # -- combos that repeat while monitoring ----------------------------------------

    def _repeat_tick(self) -> None:
        now = time.monotonic()
        for combo in self.automations.combos:
            if not combo.enabled or combo.repeat_seconds <= 0:
                self._repeat_next.pop(id(combo), None)
                continue
            due = self._repeat_next.setdefault(id(combo), now + combo.repeat_seconds)
            if now >= due:
                self.runner.start(combo)
                self._repeat_next[id(combo)] = now + combo.repeat_seconds
        for widget in self._combo_widgets:
            combo = widget.combo
            due = self._repeat_next.get(id(combo)) if combo.enabled and combo.repeat_seconds > 0 else None
            if due is None:
                widget.show_repeat_progress(None)
            else:
                widget.show_repeat_progress(max(0, min(combo.repeat_seconds, round(combo.repeat_seconds - (due - now)))), combo.repeat_seconds)


class _ComboWidget(QWidget):
    """One combo: its name, hotkey and steps."""

    def _name_free(self, new: str) -> bool:
        """Whether the new name can be used: no other combo, detection area or area has it."""
        automations = self._page.automations
        taken = {combo.name for combo in automations.combos if combo is not self.combo}
        taken |= set(self._page._area_names()) | {detection.name for detection in automations.detections}
        if new.casefold() in {name.casefold() for name in taken}:
            QMessageBox.information(self, "Name in use", f'"{new}" is already the name of something else. Every area, combo and detection area needs a name of its own.')
            return False
        return True

    def _on_renamed(self, new: str) -> None:
        old, self.combo.name = self.combo.name, new
        if hasattr(self, "_header"):
            self._header.set_name(new)  # Renamed in the list: the name above the card follows.
        self._page.automations.rename_target(old, new)  # Steps and detection areas that use it follow.
        self._delete_button.setAccessibleName(f"Delete {new}")
        self.hotkey.update_name()
        self._page.refresh_targets()
        self._page.update_tab_order()

    def __init__(self, combo: AreaCombo, page: AutomationsPage, parent: QWidget) -> None:
        super().__init__(parent)
        self.combo = combo
        self._page = page
        # What Undo and Redo bring back: the steps as they were, one list for each change.
        self._undo_stack: list[list[ComboStep]] = []
        self._redo_stack: list[list[ComboStep]] = []
        self.setObjectName(CARD_NAME)
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(*CARD_MARGINS)
        layout.setSpacing(10)

        # Its name, with Rename at the upper right (the name can also be renamed in its tile in the list).
        self._header = CardHeader(combo.name, "combo", self._name_free, self._on_renamed, self)
        layout.addWidget(self._header)
        # Which step is running, right under the name (nothing there while it is not running).
        self._status = QLabel("", self)
        self._status.setStyleSheet("font-weight: bold; color: #1a5fb4;")
        self._status.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        self._status.hide()
        layout.addWidget(self._status)

        # The name is renamed in its tile in the list. The button turns the combo on or off; it is in the box
        # below and stays usable while the rest of the box is off.
        self._switch = QPushButton(self)
        show_switch(self._switch, combo.name, "combo", combo.enabled)
        self._switch.clicked.connect(lambda: self.set_enabled(not self.combo.enabled))

        # The hotkey is set in the combo's tile in the list on the left; its button lives there (see _Tile) and is
        # kept here while no tile has it.
        self.hotkey = ActionHotkey(
            page._hotkey_service,
            lambda: combo.name,
            self,
            f"Set a hotkey that triggers every step of {combo.name} in order",
            ROW_HOTKEY_LABEL,
        )
        self.hotkey.set_hotkey(combo.hotkey)
        self.hotkey.changed.connect(self._on_hotkey_changed)
        self.hotkey.triggered.connect(lambda: page.runner.start(combo) if combo.enabled else None)
        self.hotkey.button.hide()

        # The steps: one line each, in the order they run, with an arrow between two lines.
        steps_group, group_column = make_group("Steps, one after the other", self)
        # The steps and what goes with them are greyed out while the combo is off; the buttons at the bottom are not.
        self._body = QWidget(steps_group)
        body = QVBoxLayout(self._body)
        body.setContentsMargins(0, 0, 0, 0)
        body.setSpacing(8)
        group_column.addWidget(self._body)
        repeat_row = QHBoxLayout()
        # A box in front: ticked, the combo repeats by itself; not ticked, it runs only when its hotkey is pressed
        # or something triggers it, and the seconds are greyed out.
        self._repeat_label = QCheckBox("Repeat every", self)
        self._repeat_label.setChecked(combo.repeat_seconds > 0)
        self._repeat_label.setAccessibleName(f"{combo.name}: Repeat")
        self._repeat_label.setAccessibleDescription(
            "Run this combo again and again by itself. Not ticked: it runs only when its hotkey is pressed or something triggers it"
        )
        self._repeat_label.toggled.connect(self._on_repeat_toggled)
        repeat_row.addWidget(self._repeat_label)
        self._repeat_spinbox = QSpinBox(self)
        self._repeat_spinbox.setRange(1, 86_400)
        self._repeat_spinbox.setSuffix(" s")
        self._repeat_spinbox.setValue(combo.repeat_seconds or DEFAULT_REPEAT_SECONDS)
        self._repeat_spinbox.setAccessibleName(f"{combo.name}: Repeat Every Seconds")
        self._repeat_spinbox.valueChanged.connect(self._on_repeat_changed)
        repeat_row.addWidget(self._repeat_spinbox)
        # How far it is to the next run: "3/10 s", counting up each second (nothing while Repeat is off).
        self._repeat_clock = QLabel("", self)
        self._repeat_clock.setStyleSheet("color: #555555; font-weight: bold;")
        self._repeat_clock.setAccessibleName(f"{combo.name}: time until the next repeat")
        repeat_row.addWidget(self._repeat_clock)
        repeat_row.addStretch()

        # "When [keys] is pressed, trigger:", the keys drawn as in the hotkey buttons.
        trigger_row = QHBoxLayout()
        trigger_row.setSpacing(6)
        trigger_row.addWidget(self._plain_label("When"))
        self._trigger_keys = HotkeyButton("", self)
        self._trigger_keys.setStyleSheet("QPushButton { border: none; background: transparent; }")
        self._trigger_keys.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self._trigger_keys.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
        self._trigger_keys.setAccessibleName("Its hotkey")
        trigger_row.addWidget(self._trigger_keys)
        self._trigger_after = self._plain_label("is pressed activate:")
        trigger_row.addWidget(self._trigger_after)
        trigger_row.addStretch()
        body.addLayout(trigger_row)
        self._refresh_trigger_title()

        self._steps_layout = QVBoxLayout()
        self._steps_layout.setContentsMargins(0, 0, 0, 0)
        self._steps_layout.setSpacing(0)
        body.addLayout(self._steps_layout)

        # Centered under the area lists, like the arrows between the lines.
        add_step_row = QHBoxLayout()
        add_step_row.addSpacing(_StepRow.control_offset())
        add_step_centered = QHBoxLayout()
        add_step_centered.addStretch()
        self._add_step_button = QPushButton("+ Add Step", self)
        self._add_step_button.setAccessibleName(f"Add Step to {combo.name}")
        self._add_step_button.setAccessibleDescription("Choose a timer or an area to add as the next step")
        self._add_step_button.clicked.connect(self._on_add_step)
        add_step_centered.addWidget(self._add_step_button)
        add_step_centered.addStretch()
        add_step_holder = QWidget(self)
        add_step_holder.setFixedWidth(_StepRow.AREA_WIDTH)
        add_step_holder.setLayout(add_step_centered)
        add_step_centered.setContentsMargins(0, 0, 0, 0)
        add_step_row.addWidget(add_step_holder)
        add_step_row.addStretch()
        # The add button comes right after the last step, and Repeat is under it.
        body.addLayout(add_step_row)
        self._capture_first_box = QCheckBox("Capture all areas at once, then read in the set order", self)
        self._capture_first_box.setChecked(combo.capture_first)
        self._capture_first_box.setAccessibleName(f"{combo.name}: Capture All Areas At Once")
        self._capture_first_box.setAccessibleDescription(
            "Takes the picture of every area step right when the combo starts, then reads them one after another. "
            "Off: each area is captured when its turn comes"
        )
        self._capture_first_box.toggled.connect(self._on_capture_first_changed)
        body.addWidget(self._capture_first_box)
        body.addLayout(repeat_row)

        # Undo and Redo for the changes to the steps, at the bottom left.
        history_row = QHBoxLayout()
        self._undo_button = QPushButton("Undo", self)
        self._undo_button.setAccessibleDescription("Undo the last change to the steps")
        self._undo_button.clicked.connect(self.undo)
        history_row.addWidget(self._undo_button)
        self._redo_button = QPushButton("Redo", self)
        self._redo_button.setAccessibleDescription("Do again what was undone")
        self._redo_button.clicked.connect(self.redo)
        history_row.addWidget(self._redo_button)
        history_row.addStretch()
        body.addLayout(history_row)
        layout.addWidget(steps_group)

        bottom = QHBoxLayout()
        duplicate_button = QPushButton("Duplicate", self)
        duplicate_button.setAccessibleName(f"Duplicate {combo.name}")
        duplicate_button.setAccessibleDescription("Make a copy of this combo, without its hotkey")
        duplicate_button.clicked.connect(lambda: page.duplicate_combo(self))
        bottom.addWidget(duplicate_button)
        bottom.addWidget(self._switch)  # Disable / Enable, next to Duplicate. It stays usable while the rest is off.
        delete_button = QPushButton("Delete this combo", self)
        delete_button.setStyleSheet(DANGER_BUTTON_STYLE)
        self._delete_button = delete_button
        delete_button.setAccessibleName(f"Delete {combo.name}")
        delete_button.clicked.connect(lambda: page.delete_combo(self))
        bottom.addWidget(delete_button)
        bottom.addStretch()
        # Inside the same box as the steps, at its bottom.
        group_column.addSpacing(4)
        group_column.addLayout(bottom)
        layout.addStretch(1)  # Spare room goes under the card's content.

        self._step_rows: list[_StepRow] = []
        self._build_steps()
        self._body.setEnabled(combo.enabled)
        self._repeat_label.setEnabled(combo.enabled)
        self._repeat_spinbox.setEnabled(combo.enabled and self._repeat_label.isChecked())
        # Greyed out while the combo is disabled: a click says why.
        off = lambda: f"This combo is {bold('disabled')}. Press {bold('Enable')} on this card first, to change it."
        self._covers = [DisabledCover(self._body, off, "Combo Is Disabled"), DisabledCover(self._repeat_label, off, "Combo Is Disabled")]

    def set_enabled(self, enabled: bool) -> None:
        """Turns the combo on or off (off: its hotkey and repeating do nothing; nothing is deleted)."""
        self.combo.enabled = enabled
        show_switch(self._switch, self.combo.name, "combo", enabled)
        self._body.setEnabled(enabled)
        self._repeat_label.setEnabled(enabled)
        self._repeat_spinbox.setEnabled(enabled and self._repeat_label.isChecked())
        self._page.update_tab_order()

    def _on_capture_first_changed(self, checked: bool) -> None:
        self.combo.capture_first = checked

    def _on_repeat_toggled(self, checked: bool) -> None:
        # Not ticked is saved as 0 seconds, which means it does not repeat.
        self.combo.repeat_seconds = self._repeat_spinbox.value() if checked else 0
        self._repeat_spinbox.setEnabled(checked and self.combo.enabled)
        self._page.update_tab_order()

    def _on_repeat_changed(self, value: int) -> None:
        if self._repeat_label.isChecked():
            self.combo.repeat_seconds = value
            self._page.update_tab_order()

    def show_repeat_progress(self, passed: int | None, total: int = 0) -> None:
        """"3/10 s" to the right of the repeat box: the seconds passed since the last run, out of the whole wait (None: no text)."""
        self._repeat_clock.setText(f"{passed}/{total} s" if passed is not None else "")

    def show_status(self, text: str) -> None:
        self._status.setText(f"Running: {text}" if text else "")
        self._status.setVisible(bool(text))
        found = re.match(r"Step (\d+)", text)
        running = int(found.group(1)) - 1 if found else None
        for index, row in enumerate(self._step_rows):
            row.set_running(index == running)

    def refresh_targets(self) -> None:
        for row in self._step_rows:
            row.fill_targets()

    def discard(self) -> None:
        """Release its hotkey and remove it from the page."""
        self.hotkey.set_hotkey(None)
        self.setParent(None)
        self.deleteLater()

    def _plain_label(self, text: str) -> QLabel:
        label = QLabel(text, self)
        label.setStyleSheet("border: none; background: transparent;")
        return label

    def _refresh_trigger_title(self) -> None:
        """"When [its hotkey] is pressed activate:" follows the hotkey set in the combo's tile."""
        self._trigger_keys.set_hotkey(self.combo.hotkey, "(Not set)")

    def _on_hotkey_changed(self) -> None:
        self.combo.hotkey = self.hotkey.hotkey
        self._refresh_trigger_title()
        self._page.update_tab_order()

    # -- the steps: lines in the order they run, with an arrow between two of them ----------------

    def _build_steps(self) -> None:
        old = [self._steps_layout.itemAt(index).widget() for index in range(self._steps_layout.count())]
        for widget in old:
            if widget is not None:
                widget.setParent(None)
                widget.deleteLater()
        while self._steps_layout.count():
            self._steps_layout.takeAt(0)
        self._step_rows = []
        for index, step in enumerate(self.combo.steps):
            if index:
                arrow_holder = QWidget(self)
                arrow_row = QHBoxLayout(arrow_holder)
                arrow_row.setContentsMargins(_StepRow.control_offset(), 0, 0, 0)
                arrow = QLabel("↓", arrow_holder)
                arrow.setFixedWidth(_StepRow.AREA_WIDTH)
                arrow.setAlignment(Qt.AlignmentFlag.AlignHCenter)
                arrow.setStyleSheet("color: #000000; font-size: 16px; border: none; background: transparent;")
                arrow.setAccessibleName("Then")
                arrow_row.addWidget(arrow)
                arrow_row.addStretch()
                self._steps_layout.addWidget(arrow_holder)
            row = _StepRow(self, step, index, self)
            self._step_rows.append(row)
            self._steps_layout.addWidget(row)
        self._update_history_buttons()
        self._refresh_repeat_title()
        self._page.update_tab_order()

    def _refresh_repeat_title(self) -> None:
        """"Repeat Step 1 through Step 3 every": says which lines are repeated."""
        count = len(self.combo.steps)
        if count == 0:
            text = "Repeat every"
        elif count == 1:
            text = "Repeat Step 1 every"
        else:
            text = f"Repeat Step 1 through Step {count} every"
        self._repeat_label.setText(text)

    def _on_add_step(self) -> None:
        """A small menu asks what kind of line to add: a timer or an area. It goes last, and the button stays under it."""
        menu = QMenu(self)
        timer_action = menu.addAction("Timer")
        menu.addAction("Area")
        chosen = menu.exec(self._add_step_button.mapToGlobal(self._add_step_button.rect().bottomLeft()))
        if chosen is None:
            self._add_step_button.setFocus()
            return
        self.snapshot()
        if chosen is timer_action:
            self.combo.steps.append(ComboStep(kind=KIND_TIMER, wait_ms=DEFAULT_TIMER_MS))
        else:
            self.combo.steps.append(ComboStep(target=""))  # Its list says "Select..." until one is chosen.
        self._build_steps()
        self._step_rows[-1].focus_main()

    def remove_step(self, index: int) -> None:
        self.snapshot()
        del self.combo.steps[index]
        self._build_steps()
        if self._step_rows:
            self._step_rows[min(index, len(self._step_rows) - 1)].focus_main()
        else:
            self._add_step_button.setFocus()

    # -- undo and redo for the steps ---------------------------------------------------------------

    def snapshot(self) -> None:
        """Remembers the steps as they are now, before a change, so Undo can bring them back."""
        self._undo_stack.append(copy.deepcopy(self.combo.steps))
        del self._undo_stack[:-HISTORY_LIMIT]
        self._redo_stack.clear()
        self._update_history_buttons()

    def undo(self) -> None:
        if not self._undo_stack:
            return
        self._redo_stack.append(copy.deepcopy(self.combo.steps))
        self.combo.steps = self._undo_stack.pop()
        self._after_history_step(self._undo_button)

    def redo(self) -> None:
        if not self._redo_stack:
            return
        self._undo_stack.append(copy.deepcopy(self.combo.steps))
        self.combo.steps = self._redo_stack.pop()
        self._after_history_step(self._redo_button)

    def _after_history_step(self, used: QPushButton) -> None:
        # The button used may be switched off now: the focus moves first, or it would fall to the sidebar.
        self._add_step_button.setFocus()
        self._build_steps()
        used.setFocus() if used.isEnabled() else self._add_step_button.setFocus()

    def _update_history_buttons(self) -> None:
        self._undo_button.setEnabled(bool(self._undo_stack))
        self._redo_button.setEnabled(bool(self._redo_stack))

    def target_names(self) -> list[str]:
        return self._page.target_names(exclude=self.combo)


class _StepRow(QWidget):
    """One line of a combo: a timer (wait this long) or an area (read it), and on the right the buttons to move it up or
    down or to remove it."""

    # The area list is this wide, and sits this far from the left edge of a line (so what is centered under it, like
    # the arrows between the lines, can be placed).
    AREA_WIDTH = 220
    LEFT_MARGIN = 6
    GAP = 4
    # The widths of "Step 1" and of "Area:" / "Timer:", worked out from the font once, so the words sit close together
    # whatever the font is.
    _label_widths_cache: tuple[int, int] | None = None

    @classmethod
    def _label_widths(cls) -> tuple[int, int]:
        if cls._label_widths_cache is None:
            font = QFont(QApplication.font())
            font.setBold(True)
            metrics = QFontMetrics(font)
            cls._label_widths_cache = (
                metrics.horizontalAdvance("Step 99") + 2,
                max(metrics.horizontalAdvance("Timer:"), metrics.horizontalAdvance("Area:")) + 2,
            )
        return cls._label_widths_cache

    @classmethod
    def control_offset(cls) -> int:
        """How far in from the left edge of a line the area list (and what is centered under it) starts."""
        # "Step 1" and "Area:" / "Timer:" are two lines in one column.
        return cls.LEFT_MARGIN + max(cls._label_widths()) + cls.GAP
    REMOVE_WIDTH = 28
    HIGHLIGHT_STYLE = "#stepRow { background-color: #eef4fb; border: 1px solid #1a5fb4; border-radius: 4px; }"

    def __init__(self, combo_widget: _ComboWidget, step: ComboStep, index: int, parent: QWidget) -> None:
        super().__init__(parent)
        self.setObjectName("stepRow")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self._combo_widget = combo_widget
        self.step = step
        self.target_combo: QComboBox | None = None
        self.wait_bar: WaitBar | None = None  # A line that fills while the timer waits.
        self._animation: QVariantAnimation | None = None
        # Whether the wait box was already remembered for Undo since it was clicked into.
        self._wait_remembered = False
        combo_name = combo_widget.combo.name
        step_name = f"Step {index + 1}"

        row = QHBoxLayout(self)
        row.setContentsMargins(self.LEFT_MARGIN, 3, 0, 3)
        row.setSpacing(self.GAP)
        top = Qt.AlignmentFlag.AlignTop if step.kind == KIND_TIMER else Qt.AlignmentFlag.AlignVCenter
        # "Step 1" with "Area:" or "Timer:" under it, in a column on the left.
        labels = QVBoxLayout()
        labels.setSpacing(0)
        number = QLabel(f"Step {index + 1}", self)
        number.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        number.setStyleSheet("font-weight: bold; color: #1a5fb4; border: none; background: transparent;")
        labels.addWidget(number)
        kind = QLabel("Timer:" if step.kind == KIND_TIMER else "Area:", self)
        kind.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        kind.setStyleSheet("font-weight: bold; border: none; background: transparent;")
        labels.addWidget(kind)
        label_holder = QWidget(self)
        label_holder.setFixedWidth(max(self._label_widths()))
        label_holder.setLayout(labels)
        labels.setContentsMargins(0, 0, 0, 0)
        row.addWidget(label_holder, 0, top)

        if step.kind == KIND_TIMER:
            # The timer sits in a place as wide as the area list, centered in it, so it lines up with the lists above
            # and below it and the buttons after it are where they are on an area line.
            holder = QWidget(self)
            holder.setFixedWidth(self.AREA_WIDTH)
            column = QVBoxLayout(holder)
            column.setContentsMargins(0, 0, 0, 0)
            column.setSpacing(2)
            line = QHBoxLayout()
            line.addStretch()
            self._wait_spinbox = QSpinBox(self)
            self._wait_spinbox.setRange(0, WAIT_MS_MAX)
            self._wait_spinbox.setSingleStep(100)
            self._wait_spinbox.setValue(step.wait_ms)
            self._wait_spinbox.setAccessibleName(f"{combo_name}, {step_name}: Wait in Milliseconds")
            self._wait_spinbox.valueChanged.connect(self._on_wait_changed)
            self._wait_spinbox.editingFinished.connect(self._on_wait_finished)
            line.addWidget(self._wait_spinbox)
            line.addWidget(QLabel("ms", self))
            self.wait_bar = WaitBar(self)
            line.addWidget(self.wait_bar)
            line.addStretch()
            column.addLayout(line)
            hint = QLabel("(1000ms = 1s)", self)
            hint.setStyleSheet(SECONDARY_TEXT_STYLE)
            hint.setAlignment(Qt.AlignmentFlag.AlignHCenter)
            column.addWidget(hint)
            row.addWidget(holder)
            self._main = self._wait_spinbox
        else:
            self.target_combo = QComboBox(self)
            self.target_combo.setFixedWidth(self.AREA_WIDTH)
            self.target_combo.setAccessibleName(f"{combo_name}, {step_name}: What to Trigger")
            self.fill_targets()
            self.target_combo.currentIndexChanged.connect(self._on_target_changed)
            row.addWidget(self.target_combo)
            self._main = self.target_combo

        row.addSpacing(10)
        self.remove_button = QPushButton("✕", self)
        self.remove_button.setFixedWidth(self.REMOVE_WIDTH)
        self.remove_button.setAccessibleName(f"Remove {step_name} from {combo_name}")
        self.remove_button.clicked.connect(lambda: combo_widget.remove_step(index))
        row.addWidget(self.remove_button, 0, top)
        row.addStretch(1)

    def focus_main(self) -> None:
        """Puts the keyboard on the line's own control (its area or its wait)."""
        self._main.setFocus()

    def set_running(self, running: bool) -> None:
        """The line the combo is on right now is marked; a timer's bar fills while it waits."""
        self.setStyleSheet(self.HIGHLIGHT_STYLE if running else "")
        if self.wait_bar is None:
            return
        if self._animation is not None:
            self._animation.stop()
            self._animation = None
        if running and self.step.wait_ms > 0:
            animation = QVariantAnimation(self)
            animation.setDuration(self.step.wait_ms)
            animation.setStartValue(0.0)
            animation.setEndValue(1.0)
            animation.valueChanged.connect(lambda value: self.wait_bar.set_fraction(float(value)))
            animation.start()
            self._animation = animation
        else:
            self.wait_bar.set_fraction(None)

    def fill_targets(self) -> None:
        """The current list of what can be read, with this step's choice
        selected (marked Not Found if it no longer exists)."""
        if self.target_combo is None:
            return
        names = self._combo_widget.target_names()
        automations = self._combo_widget._page.automations
        own = {d.name for d in automations.detections} | {c.name for c in automations.combos}
        fill_target_combo(self.target_combo, names, own, self.step.target, MISSING_SUFFIX)

    def _on_target_changed(self) -> None:
        self._combo_widget.snapshot()
        self.step.target = self.target_combo.currentData() or ""

    def _on_wait_changed(self, value: int) -> None:
        if not self._wait_remembered:
            # The first change since the box was clicked into is the one Undo goes back past.
            self._wait_remembered = True
            self._combo_widget.snapshot()
        self.step.wait_ms = value
        self._combo_widget._page.update_tab_order()  # The combo's tile shows the timer symbol while a wait is in it.

    def _on_wait_finished(self) -> None:
        self._wait_remembered = False


class _SettingsWindow(SlidePanel):
    """The settings of Automations: a panel that slides up from the bottom of the page, with a close button at the top
    right. Esc, a click outside it or the close button close it."""

    FROM_BOTTOM = True

    def __init__(self, content: QWidget, page: QWidget) -> None:
        super().__init__(page, "automationsSettingsWindow")
        self.setAccessibleName("Automations Settings")
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 12, 20, 16)
        layout.setSpacing(10)
        header = QHBoxLayout()
        title = QLabel("Automations Settings", self)
        title.setStyleSheet("font-size: 16px; font-weight: bold;")
        header.addWidget(title)
        header.addStretch()
        self._close_button = QPushButton("Close", self)
        self._close_button.setAccessibleName("Close Automations Settings")
        self._close_button.clicked.connect(self.slide_out)
        header.addWidget(self._close_button)
        layout.addLayout(header)
        content.setParent(self)
        layout.addWidget(content)
        content.show()
        self.focus_widget = content._auto_checkbox

    def panel_width(self, page_width: int) -> int:
        return page_width


class _Tile(QPushButton):
    """One detection area or combo in the list on the left: its name, a grey line about it, and on the right what
    needs a look (a missing hotkey or picture, or that it is off). The settings are in its card on the right."""

    def __init__(self, card: QWidget, page: AutomationsPage) -> None:
        super().__init__(page)
        self.card = card
        self._page = page
        self.setObjectName(TILE_NAME)
        self.setCheckable(True)
        self.setStyleSheet(TILE_STYLE)
        # Reached with Tab (the black border shows then), but a click only picks it: no black border from a click.
        self.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        self.setFixedHeight(56)
        self.signature = _tile_texts(card)  # What it shows, to know whether it has to be made again.
        name, sub, flag, bad, timer = self.signature
        if isinstance(card, _ComboWidget):
            self._fill_combo(card, name, sub, flag)
            return
        # A detection area.
        layout = QHBoxLayout(self)
        layout.setContentsMargins(12, 6, 10, 6)
        layout.setSpacing(8)
        column = QVBoxLayout()
        column.setSpacing(0)
        # Double-click or right-click the name to rename it.
        name_label = InlineName(card.detection.name, card._name_free, card._on_renamed, self, font_size=15)
        # What needs a look (no detection area set yet, or that it is off) follows the grey line.
        # Missing things: alone when there is nothing else to say, else in brackets after the target.
        note = flag if flag and flag != "Off" else ""
        sub_label = QLabel(f"{sub} ({note})" if sub and note else sub or note, self)
        sub_label.setStyleSheet(
            f"color: {ERROR_COLOR if bad else '#555555'}; font-size: 12px; border: none; background: transparent;"
        )
        column.addWidget(name_label)
        underline_row = QHBoxLayout()
        underline_row.setContentsMargins(0, 0, 0, 0)
        underline = QFrame(self)
        underline.setFixedHeight(1)
        underline.setStyleSheet("QFrame { border: none; background-color: #000000; }")
        underline_row.addWidget(underline, 85)
        underline_row.addStretch(15)
        column.addLayout(underline_row)
        column.addWidget(sub_label)
        layout.addLayout(column, 1)
        sub_label.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
        # The match right now, left of the button, only while this detection area is watched.
        self._percent_label = QLabel(self)
        self._percent_label.setStyleSheet("font-weight: bold; border: none; background: transparent;")
        self._percent_label.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
        # Room for the whole "100%" from the start, so the end of it is never cut off as the number grows.
        self._percent_label.setMinimumWidth(self._percent_label.fontMetrics().horizontalAdvance("100%") + 12)
        self._add_timer_mark(layout, timer)  # Left of the match number and the button.
        layout.addWidget(self._percent_label, 0, Qt.AlignmentFlag.AlignVCenter)
        # Starts or stops only this detection area.
        self._watch_button = QPushButton(self)
        self._watch_button.clicked.connect(lambda: card._section.toggle_watching(card.detection))
        layout.addWidget(self._watch_button, 0, Qt.AlignmentFlag.AlignVCenter)
        self._watch_cover = DisabledCover(
            self._watch_button,
            lambda: f"This detection area is {bold('disabled')}. Press {bold('Enable')} on its card first, to monitor it.",
            "Detection Area Is Disabled",
        )
        self._name_text = name
        self._add_delete_checkbox(layout, card, name)
        self._add_off_tag(flag == "Off")
        self.show_watching()
        self.setAccessibleName(", ".join(part for part in (name, sub, flag) if part))

    def set_active(self, active: bool) -> None:
        """The tile looks pressed in while what it stands for is running."""
        if bool(self.property("active")) != active:
            self.setProperty("active", active)
            self.style().unpolish(self)
            self.style().polish(self)

    def _add_timer_mark(self, layout: QHBoxLayout, words: str) -> None:
        """The timer symbol on a tile whose settings use time (a wait, a pause before it can trigger again, a repeat). Nothing is
        there otherwise. `words` say what the time is for: they are its hint and its name for a screen reader."""
        if not words:
            return
        mark = QLabel("\U0001F550", self)  # A clock face (colored emoji).
        font = QFont(TIMER_FONTS[0], 12)
        font.setFamilies(TIMER_FONTS)
        mark.setFont(font)
        mark.setStyleSheet("border: none; background: transparent;")
        mark.setToolTip(words)
        mark.setAccessibleName(f"Uses time: {words}")
        layout.addWidget(mark, 0, Qt.AlignmentFlag.AlignVCenter)

    def _add_off_tag(self, off: bool) -> None:
        """A tag at the bottom of the tile that says it is disabled. An enabled one has nothing there."""
        self._off_tag = None
        if not off:
            return
        tag = QLabel("Disabled", self)
        tag.setStyleSheet(
            "color: #000000; background-color: #e6e6e6; border: 1px solid #b5b5b5; border-radius: 9px;"
            " padding: 1px 12px; font-size: 11px; font-weight: bold;"
        )
        # The rest of a disabled tile (its name and the lines of text) is faded to grey; the tag stays black.
        for label in self.findChildren(QLabel):
            if label is not tag and label.text():
                effect = QGraphicsOpacityEffect(label)
                effect.setOpacity(0.45)
                label.setGraphicsEffect(effect)
        tag.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
        tag.adjustSize()
        self._off_tag = tag
        self._center_off_tag()

    def _center_off_tag(self) -> None:
        tag = getattr(self, "_off_tag", None)
        if tag is not None:
            tag.move((self.width() - tag.width()) // 2, self.height() - tag.height() - 5)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._center_off_tag()

    def show_watching(self) -> None:
        """The button on a detection area's tile: Start Monitoring, or Stop Monitoring while it is watched."""
        card = self.card
        if not isinstance(card, _DetectionWidget):
            return
        watching = card._section.is_watching(card.detection)
        percent = card._section.last_percent(card.detection)
        shown = (watching, card.detection.enabled, None if percent is None else round(percent))
        if shown == getattr(self, "_shown_watching", None):
            return  # Nothing the tile shows has changed (this runs at every look while monitoring).
        self._shown_watching = shown
        self._percent_label.setText(f"{percent:.0f}%" if percent is not None else "0%")
        self._percent_label.setVisible(watching)
        self._watch_button.setText("Stop Monitoring" if watching else "Start Monitoring")
        # A disabled detection area can't be watched: its button is greyed out and does nothing.
        self._watch_button.setEnabled(card.detection.enabled)
        self._watch_button.setStyleSheet(DANGER_BUTTON_STYLE if watching else START_BUTTON_STYLE)
        self._watch_button.setAccessibleName(f"{'Stop' if watching else 'Start'} monitoring {self._name_text}")
        self._watch_button.setAccessibleDescription(
            "Stop watching only this detection area" if watching else "Watch only this detection area"
        )

    def _fill_combo(self, card: "_ComboWidget", name: str, sub: str, flag: str) -> None:
        """A combo's tile: the name (double-click or right-click it to rename), a black line, how many steps, and on the
        right its hotkey button, so the hotkey is set here like in the Read Areas list."""
        layout = QHBoxLayout(self)
        layout.setContentsMargins(12, 6, 10, 6)
        layout.setSpacing(8)
        column = QVBoxLayout()
        column.setSpacing(0)
        self._name = InlineName(card.combo.name, card._name_free, card._on_renamed, self, font_size=15)
        column.addWidget(self._name)
        underline_row = QHBoxLayout()
        underline_row.setContentsMargins(0, 0, 0, 0)
        underline = QFrame(self)
        underline.setFixedHeight(1)
        underline.setStyleSheet("QFrame { border: none; background-color: #000000; }")
        underline_row.addWidget(underline, 85)
        underline_row.addStretch(15)
        column.addLayout(underline_row)
        sub_label = QLabel(sub, self)
        sub_label.setStyleSheet("color: #555555; font-size: 12px; border: none; background: transparent;")
        sub_label.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
        column.addWidget(sub_label)
        layout.addLayout(column, 1)
        self._add_timer_mark(layout, timer_words(card))  # Left of "Hotkey:".
        hotkey_label = QLabel("Hotkey:", self)
        hotkey_label.setStyleSheet("border: none; background: transparent;")
        hotkey_label.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
        layout.addWidget(hotkey_label, 0, Qt.AlignmentFlag.AlignVCenter)
        button = card.hotkey.button
        button.setParent(self)
        layout.addWidget(button, 0, Qt.AlignmentFlag.AlignVCenter)
        button.show()
        self._add_delete_checkbox(layout, card, name)
        self._add_off_tag(flag == "Off")
        self.setAccessibleName(f"{name}, {sub}{', disabled' if flag == 'Off' else ''}")

    def _add_delete_checkbox(self, layout: QHBoxLayout, card: QWidget, name: str) -> None:
        """The box at the left of the tile that ticks it for deleting. It shows only while picking what to delete."""
        self.delete_checkbox = QCheckBox(self)
        self.delete_checkbox.setAccessibleName(f"Delete {name}")
        self.delete_checkbox.toggled.connect(lambda ticked: self._page._on_ticked(card, ticked))
        self.delete_checkbox.toggled.connect(lambda ticked: strike_tile(self, ticked))  # Ticked: a line goes through its name.
        self.delete_checkbox.hide()
        layout.insertWidget(0, self.delete_checkbox, 0, Qt.AlignmentFlag.AlignVCenter)

    def set_delete_mode(self, on: bool) -> None:
        """While picking what to delete the tile shows its box, and what is in it is greyed out and lets a click
        through to the tile (so a click on the tile ticks it)."""
        self.delete_checkbox.setVisible(on)
        tag = getattr(self, "_off_tag", None)
        if tag is not None:
            tag.setVisible(not on)  # Hidden while picking what to delete.
        for inside in self.findChildren(QWidget):
            if inside is self.delete_checkbox or inside is getattr(self, "_off_tag", None):
                continue
            inside.setEnabled(not on)
            inside.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, on)
        if not on:
            self._shown_watching = None  # Everything was just switched back on: the button is set again.
            self.show_watching()  # A disabled detection area's button stays greyed out.

    def release(self) -> None:
        """Called before the tile goes away: the hotkey button is given back to its combo, or it would go with the tile."""
        card = self.card
        if isinstance(card, _ComboWidget):
            try:
                button = card.hotkey.button
                button.hide()
                button.setParent(card)
                # It may have been greyed out while picking what to delete.
                button.setEnabled(True)
                button.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, False)
            except RuntimeError:
                pass  # The combo itself is already gone.


# Fonts that have the clock picture, in the order tried.
TIMER_FONTS = ["Segoe UI Emoji", "Apple Color Emoji", "Noto Color Emoji"]


def _seconds(milliseconds: int) -> str:
    return f"{milliseconds / 1000:g} s"


def timer_words(card: QWidget) -> str:
    """What time a card's settings use, in words ("" when none): a detection area's wait before reading and its pause before it can
    fire again, a combo's repeat and its wait lines."""
    if isinstance(card, _ComboWidget):
        combo = card.combo
        found = []
        if combo.repeat_seconds:
            found.append(f"repeats every {combo.repeat_seconds} s")
        waits = [step.wait_ms for step in combo.steps if step.kind == KIND_TIMER and step.wait_ms > 0]
        if waits:
            found.append(f"waits {_seconds(sum(waits))} in all")
        return ", ".join(found)
    detection = card.detection
    found = []
    if detection.wait_ms > 0:
        found.append(f"waits {_seconds(detection.wait_ms)} before reading")
    if detection.cooldown_seconds > 0:
        found.append(f"does not trigger again for {detection.cooldown_seconds} s")
    return ", ".join(found)


def _tile_texts(card: QWidget) -> tuple[str, str, str, bool, str]:
    """(name, the grey line, what needs a look, whether that is a problem, what time it uses) for a card's tile."""
    timer = timer_words(card)
    if isinstance(card, _ComboWidget):
        combo = card.combo
        count = len(combo.steps)
        sub = f"{count} step{'' if count == 1 else 's'}" + (f", every {combo.repeat_seconds} s" if combo.repeat_seconds else "")
        if not combo.enabled:
            return combo.name, sub, "Off", False, timer
        return combo.name, sub, combo.hotkey or "No hotkey", not combo.hotkey, timer
    detection = card.detection
    sub = f"\u2192 {detection.target}" if detection.target else ""
    if not detection.enabled:
        return detection.name, sub, "Off", False, timer
    missing = [what for what, there in (("detection area", detection.is_set), ("trigger", bool(detection.target))) if not there]
    if not missing:
        return detection.name, sub, "", False, timer
    return detection.name, sub, "Missing " + " and ".join(missing), True, timer

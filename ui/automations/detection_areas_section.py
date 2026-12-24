"""The Detection Areas part of the Automations tab: each one watches a spot
on screen for a picture and reads something when the screen matches it. The section
edits the DetectionArea list and starts/stops monitoring; the watching
itself happens in detection_service.DetectionMonitor."""
import logging
import os
from collections.abc import Callable

from PIL import Image
from PySide6.QtCore import QRect, Qt, QTimer, Signal
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent, QColor
from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QColorDialog,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QHBoxLayout,
    QListWidget,
    QLabel,
    QMessageBox,
    QPushButton,
    QSlider,
    QRadioButton,
    QSpinBox,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

from services.automation import process_service
from services.automation.automation_service import WAIT_MS_MAX, Automations
from services.automation.detection_service import WAIT_MS_DEFAULT, DetectionArea, DetectionMonitor, reaches
from services.hotkeys.hotkey_service import HotkeyService
from ui.hotkeys.action_hotkey import ActionHotkey
from ui.read_areas.area_selector_overlay import AreaSelectorOverlay
from ui.read_areas.screen_sketch import is_outside_screens
from ui.automations.automation_card_parts import fill_target_combo, make_group, show_switch
from ui.constants import (
    CARD_MARGINS,
    CARD_NAME,
    DANGER_BUTTON_STYLE,
    SECONDARY_TEXT_STYLE,
    START_BUTTON_STYLE,
    card_style,
)
from ui.widgets.locked_notice import DisabledCover
from ui.widgets.popup_text import bold
from ui.widgets.rename import CardHeader, ask_copy_name
from ui.read_areas.screen_snapshot import pil_to_qpixmap
from ui.widgets.match_slider import MatchSlider
from ui.widgets.wait_bar import WaitBar

# The lights next to Match and Text: a dot, in green, yellow (within this many percent of matching), red or grey.
DOT = "\u25cf"
# The light for the text is a small dot.
TEXT_DOT_SIZE = 20
GREEN_DOT, YELLOW_DOT, RED_DOT, GREY_DOT = "#2e9e4f", "#e0b400", "#c62828", "#9aa0a6"
CLOSE_PERCENT = 10
MISSING_SUFFIX = " (Not Found)"
PICTURE_HEIGHT = 32
# The empty square shown while no area is set.
EMPTY_SQUARE = 46
# The match slider moves this many percent at a time, from this many steps up to 100%.
MATCH_STEP = 5
# The text color tolerance slider moves this many percent at a time.
TOLERANCE_STEP = 5
MATCH_STEP_MIN = 1
# How long Windows' minimize animation takes before the screen behind this
# app can be captured.
MINIMIZE_SETTLE_MS = 200


# How long the program's line stays lit when the person is taken to it.
LIGHT_MS = 2500

class DetectionAreasSection(QWidget):
    # Carried over from the monitor's thread.
    _fired = Signal(object)
    _status = Signal(object, object, object, object)
    # A detection area was added or removed (its controls came or went).
    structure_changed = Signal()
    # Something the list shows about a detection area changed (its name, whether it is on, its target).
    list_changed = Signal()
    # Monitoring started (True) or stopped (False), for the combos that repeat while it runs.
    monitoring_changed = Signal(bool)
    # A short word for the page to show under its top row for a moment.
    message = Signal(str)
    # A detection area started or stopped being monitored (the buttons in the list follow it).
    watch_changed = Signal()
    # A watched detection area has a new match number (the tiles in the list show it).
    match_changed = Signal()
    # Said on the screen: the text, and whether it is good news.
    fired = Signal(object)  # A Detection Area matched and its target is started (the detection area).
    fire_done = Signal(object)  # Its target has done what it was started for (the detection area).
    notice = Signal(str, bool)
    # The person turned starting with a program on or off, or chose another program.
    auto_choice_changed = Signal()

    def __init__(
        self,
        automations: Automations,
        hotkey_service: HotkeyService,
        target_names: Callable[[object], list[str]],
        run_target: Callable[[str, Callable[[], None]], bool],
        capture: Callable[[tuple[int, int, int, int]], Image.Image],
        has_text: Callable[[Image.Image], bool],
        card_stack: QStackedWidget,
        parent: QWidget | None = None,
    ) -> None:
        """target_names(exclude): what a detection area can read.
        run_target(name, on_done): read it (see ComboRunner).
        capture / has_text: see DetectionMonitor.
        card_stack: where each detection area's settings are shown (the page shows the one that is picked)."""
        super().__init__(parent)
        self._card_stack = card_stack
        self.automations = automations
        self._hotkey_service = hotkey_service
        self._target_names = target_names
        self._run_target = run_target
        self._capture = capture
        self._widgets: list[_DetectionWidget] = []
        self._overlay: AreaSelectorOverlay | None = None
        self._minimized_for_pick = False
        # The detection areas being watched right now (by id). Each one is started or stopped by itself, or all at once.
        self._watched: set[int] = set()
        self._last_percent: dict[int, float | None] = {}
        self.monitor = DetectionMonitor(
            detections=lambda: [d for d in self.automations.detections if id(d) in self._watched],
            capture=capture,
            has_text=has_text,
            on_fire=self._fired.emit,
            on_status=self._status.emit,
            is_allowed=self._detection_allowed,
        )
        self._fired.connect(self._on_fired)
        self._status.connect(self._on_status)

        # The settings of Automations (shown in a window over the page): starting monitoring by itself.
        layout = QVBoxLayout(self)
        layout.setContentsMargins(10, 8, 10, 8)
        layout.setSpacing(8)

        # The button that starts or stops every detection area, and the words about what is watched. The page puts
        # them in its top row.
        self._monitor_button = QPushButton("Start Monitoring All Areas", self)
        self._monitor_button.clicked.connect(self._on_monitor_clicked)
        self.monitor_button = self._monitor_button
        self._monitor_cover = DisabledCover(
            self._monitor_button,
            lambda: f"Every detection area is {bold('disabled')}. Enable one first, to start monitoring.",
            "Nothing to Monitor",
        )
        self._bar_status = QLabel(self)
        self.status_label = self._bar_status
        self._refresh_monitoring()

        # Making a detection area: the hotkey that opens the picker, and what the picker does. These are shown in the
        # Settings tab (the main window puts this widget there), not in this panel.
        self.pick_settings = QWidget(self)
        pick_column = QVBoxLayout(self.pick_settings)
        pick_column.setContentsMargins(0, 0, 0, 0)
        pick_column.setSpacing(8)
        controls = QHBoxLayout()
        # The page puts this button in its own top row.
        self._add_button = QPushButton("+ Add Detection Area", self)
        self._add_button.setAccessibleDescription(
            "Add a detection area: when the screen matches it, something is triggered"
        )
        self._add_button.clicked.connect(self._on_add)
        self.first_focus_widget = self._add_button
        self.add_button = self._add_button
        self._pick_hotkey = ActionHotkey(
            hotkey_service,
            lambda: "Pick a Detection Area",
            self,
            "Set a hotkey that opens the area picker from anywhere, then asks which detection area gets it",
        )
        self._pick_hotkey.changed.connect(self._on_pick_hotkey_changed)
        self._pick_hotkey.triggered.connect(self._on_pick_hotkey_pressed)
        controls.addWidget(self._pick_hotkey.button)
        controls.addWidget(QLabel("to Create a Detection Area", self))
        controls.addStretch()
        pick_column.addLayout(controls)
        self._freeze_checkbox = QCheckBox("Freeze Screen", self)
        self._freeze_checkbox.setAccessibleDescription("Freeze the screen while you drag out a detection area")
        self._freeze_checkbox.toggled.connect(self._on_freeze_changed)
        pick_column.addWidget(self._freeze_checkbox)
        self._minimize_checkbox = QCheckBox("Minimize GameTextReader Before Capturing", self)
        self._minimize_checkbox.setChecked(True)
        self._minimize_checkbox.setAccessibleDescription(
            "Minimize this app's own window while you drag out a detection area, so it isn't in the detection area"
        )
        self._minimize_checkbox.toggled.connect(self._on_minimize_changed)
        pick_column.addWidget(self._minimize_checkbox)

        # Monitoring can start by itself when the game runs. It is kept with the layout: a layout is for one game.
        auto_row = QHBoxLayout()
        self._auto_checkbox = QCheckBox("Start monitoring when this program runs:", self)
        self._auto_checkbox.setAccessibleDescription(
            "Monitoring starts by itself some seconds after the program you choose starts, for every detection area"
        )
        self._auto_checkbox.toggled.connect(self._on_auto_toggled)
        auto_row.addWidget(self._auto_checkbox)
        self._program_label = QLabel(self)
        self._program_label.setStyleSheet("font-weight: bold;")
        auto_row.addWidget(self._program_label)
        self._pick_program_button = QPushButton("Select a program...", self)
        self._pick_program_button.setAccessibleDescription("Choose the program, from the ones on the taskbar or by finding its file")
        self._pick_program_button.clicked.connect(self._on_select_program)
        auto_row.addWidget(self._pick_program_button)
        auto_row.addSpacing(12)
        auto_row.addWidget(QLabel("Wait", self))
        self._auto_wait = QSpinBox(self)
        self._auto_wait.setRange(0, 3600)
        self._auto_wait.setSuffix(" s")
        self._auto_wait.setAccessibleName("Seconds to wait after the program starts")
        self._auto_wait.valueChanged.connect(self._on_auto_wait_changed)
        auto_row.addWidget(self._auto_wait)
        auto_row.addSpacing(12)
        self._auto_stop_checkbox = QCheckBox("Stop monitoring when the program closes", self)
        self._auto_stop_checkbox.setAccessibleDescription("Stop monitoring when the program is closed")
        self._auto_stop_checkbox.toggled.connect(self._on_auto_stop_toggled)
        auto_row.addWidget(self._auto_stop_checkbox)
        auto_row.addStretch()
        layout.addLayout(auto_row)
        # Looks every couple of seconds while that is on: waiting for the program, then counting down.
        self._auto_timer = QTimer(self)
        self._auto_timer.setInterval(2000)
        self._auto_timer.timeout.connect(self._auto_tick)
        self._auto_state = "idle"  # "idle", "waiting" (counting down), "started" (it started monitoring)
        self._update_bar_status()

    # -- loading and the target lists ---------------------------------------

    def refresh(self) -> None:
        """Rebuild from automations (e.g. after loading a layout)."""
        self.stop_monitoring(announce=False)
        for widget in self._widgets:
            widget.discard()
        self._widgets = []
        for detection in self.automations.detections:
            self._add_widget(detection)
        self._pick_hotkey.set_hotkey(self.automations.pick_area_hotkey)
        self._freeze_checkbox.blockSignals(True)
        self._freeze_checkbox.setChecked(self.automations.freeze_while_picking)
        self._freeze_checkbox.blockSignals(False)
        self._minimize_checkbox.blockSignals(True)
        self._minimize_checkbox.setChecked(self.automations.minimize_while_picking)
        self._minimize_checkbox.blockSignals(False)
        self._show_auto_settings()
        # Monitoring never starts by itself when a layout loads: it starts with the button, or (if the user turned
        # that on) when the chosen program runs.

    def refresh_targets(self) -> None:
        for widget in self._widgets:
            widget.fill_targets()

    def shutdown(self) -> None:
        """Stop watching the screen, e.g. as the app closes."""
        self.monitor.stop()

    # -- monitoring ---------------------------------------------------------------
    # Each detection area is watched or not by itself; the monitor's thread runs while any is.

    @property
    def is_monitoring(self) -> bool:
        return bool(self._watched)

    def is_watching(self, detection: DetectionArea) -> bool:
        return id(detection) in self._watched

    def start_monitoring(self) -> bool:
        """Watches every detection area that is on and ready. False if there is none."""
        ready = [d for d in self.automations.detections if d.enabled and not self._needs(d)]
        if not ready:
            return False
        self._set_watching(ready, True)
        return True

    def stop_monitoring(self, announce: bool = True) -> None:
        """Stops watching every detection area."""
        was = bool(self._watched)
        for widget in self._widgets:
            self._set_watching([widget.detection], False, announce=False, refresh=False)
        self._watched.clear()
        self._refresh_monitoring()
        if was:
            if announce:
                _announce(self, "Monitoring stopped")
                self.notice.emit("Monitoring Off", False)
            self.monitoring_changed.emit(False)
        self.watch_changed.emit()

    def toggle_watching(self, detection: DetectionArea) -> None:
        """Starts or stops watching one detection area (what its button in the list does)."""
        if self.is_watching(detection):
            self._set_watching([detection], False)
            return
        problem = ""
        if not detection.enabled:
            problem = f"{detection.name} is disabled. Press Enable in its settings first."
        elif self._needs(detection):
            problem = f"{detection.name} needs {' and '.join(self._needs(detection))}."
        if problem:
            QMessageBox.information(self.window(), "Cannot Start Monitoring", problem)
            return
        self._set_watching([detection], True)

    def _set_watching(
        self, detections: list[DetectionArea], on: bool, announce: bool = True, refresh: bool = True
    ) -> None:
        was = bool(self._watched)
        for detection in detections:
            self.monitor.forget(detection)
            if on:
                self._watched.add(id(detection))
            else:
                self._watched.discard(id(detection))
                self._on_status(detection, None, None, None)  # Its lights go grey.
        if self._watched:
            self.monitor.start()  # Does nothing if it already runs.
        if not refresh:
            return
        self._refresh_monitoring()
        now = bool(self._watched)
        if announce and was != now:
            _announce(self, "Monitoring started" if now else "Monitoring stopped")
            self.notice.emit("Monitoring On" if now else "Monitoring Off", now)
        if was != now:
            self.monitoring_changed.emit(now)
        self.watch_changed.emit()

    # -- starting by itself when a program runs -------------------------------------

    def _detection_allowed(self, detection: DetectionArea) -> bool:
        """On the monitor's thread: a detection area that is only for while the program is in front is looked at only
        then."""
        program = self.automations.auto_monitor_program
        return not (detection.only_when_in_front and program) or process_service.is_in_front(program)

    def _show_auto_settings(self) -> None:
        automations = self.automations
        for box, value in (
            (self._auto_checkbox, automations.auto_monitor),
            (self._auto_stop_checkbox, automations.auto_monitor_stop_on_close),
        ):
            box.blockSignals(True)
            box.setChecked(value)
            box.blockSignals(False)
        self._auto_wait.blockSignals(True)
        self._auto_wait.setValue(automations.auto_monitor_wait_seconds)
        self._auto_wait.blockSignals(False)
        self._program_label.setText(automations.auto_monitor_program or "No program chosen")
        self._program_label.setAccessibleName(f"Program: {automations.auto_monitor_program or 'none chosen'}")
        for widget in self._widgets:
            widget.show_program_dependent()
        self._auto_state = "idle"
        if automations.auto_monitor and automations.auto_monitor_program:
            self._auto_timer.start()
            self._auto_tick()
        else:
            self._auto_timer.stop()

    def focus_program_setting(self) -> None:
        """The keyboard goes to the button that picks the program (the settings window is open when this is called), and the program's
        line is lit for a moment, so the eye finds it."""
        self._pick_program_button.setFocus()
        self._program_label.setStyleSheet("font-weight: bold; background-color: #fff4dc; color: #8a5200; padding: 2px 6px;")
        QTimer.singleShot(LIGHT_MS, lambda: self._program_label.setStyleSheet("font-weight: bold;"))

    def turn_off_auto_monitor(self) -> None:
        """Starting monitoring when the program runs is turned off, as if the box was unticked."""
        self._auto_checkbox.setChecked(False)

    def _on_auto_toggled(self, checked: bool) -> None:
        self.automations.auto_monitor = checked
        if checked and not self.automations.auto_monitor_program:
            self._on_select_program()
        self._show_auto_settings()
        self.auto_choice_changed.emit()

    def _on_auto_wait_changed(self, value: int) -> None:
        self.automations.auto_monitor_wait_seconds = value

    def _on_auto_stop_toggled(self, checked: bool) -> None:
        self.automations.auto_monitor_stop_on_close = checked

    def _set_program(self, program: str) -> None:
        self.automations.auto_monitor_program = program
        self._show_auto_settings()
        self.auto_choice_changed.emit()

    def _on_select_program(self) -> None:
        dialog = _ProgramDialog(process_service.taskbar_programs(), self.automations.auto_monitor_program, self.window())
        if dialog.exec() == QDialog.DialogCode.Accepted and dialog.chosen:
            self._set_program(dialog.chosen)

    def _auto_tick(self) -> None:
        """Waiting for the program: once it runs, counts down and then starts monitoring; stops when it closes."""
        program = self.automations.auto_monitor_program
        if not (self.automations.auto_monitor and program):
            return
        running = process_service.is_running(program)
        if running and self._auto_state == "idle":
            self._auto_state = "waiting"
            wait = self.automations.auto_monitor_wait_seconds
            _announce(self, f"{program} is running. Monitoring starts in {wait} seconds")
            QTimer.singleShot(wait * 1000, self._auto_start_now)
        elif not running and self._auto_state != "idle":
            if self._auto_state == "started" and self.automations.auto_monitor_stop_on_close and self.is_monitoring:
                self.stop_monitoring()
            self._auto_state = "idle"

    def _auto_start_now(self) -> None:
        if self._auto_state != "waiting":
            return
        program = self.automations.auto_monitor_program
        if not (self.automations.auto_monitor and program and process_service.is_running(program)):
            self._auto_state = "idle"
            return
        if not self.is_monitoring:
            if not self.start_monitoring():
                QTimer.singleShot(5000, self._auto_start_now)  # Nothing is ready to watch yet: looks again soon.
                return
        self._auto_state = "started"

    def check_now(self, detection: DetectionArea) -> None:
        self.monitor.check_now(detection)

    def _on_monitor_clicked(self) -> None:
        if self.is_monitoring:
            self.stop_monitoring()
            return
        if not self.start_monitoring():
            QMessageBox.information(
                self.window(),
                "Cannot Start Monitoring",
                self._setup_problems() or "Every detection area that is ready is disabled.",
            )

    def _needs(self, detection: DetectionArea) -> list[str]:
        """What a detection area is missing before it can be watched."""
        needs = []
        if not detection.is_set:
            needs.append("a spot to watch (Set Detection Area)")
        if detection.target not in self._target_names(detection):
            needs.append('something to trigger ("When it matches")')
        return needs

    def _setup_problems(self) -> str | None:
        """None if at least one detection area is ready to monitor;
        otherwise what's missing, for the user."""
        missing = []
        for detection in self.automations.detections:
            needs = self._needs(detection)
            if not needs:
                return None
            missing.append(f"{detection.name} needs {' and '.join(needs)}.")
        if not missing:
            return 'There are no detection areas yet.\nAdd one with "+ Add Detection Area" first.'
        return "No detection area is ready yet.\n\n" + "\n".join(missing)

    def _refresh_monitoring(self) -> None:
        # Green to start, red to stop, so the button also says whether anything is watched.
        running = bool(self._watched)
        self._monitor_button.setText("Stop Monitoring All Areas" if running else "Start Monitoring All Areas")
        self._monitor_button.setStyleSheet(DANGER_BUTTON_STYLE if running else START_BUTTON_STYLE)
        # With detection areas that are all disabled there is nothing to start: the button is greyed out. (With
        # none at all it stays, and says why when pressed.)
        detections = self.automations.detections
        usable = running or not detections or any(d.enabled for d in detections)
        if not usable and self._monitor_button.hasFocus():
            self._add_button.setFocus()  # A focused button that is about to be disabled would drop the focus on the sidebar.
        self._monitor_button.setEnabled(usable)
        for widget in self._widgets:
            widget.show_monitoring(self.is_watching(widget.detection))
        self._update_bar_status()

    def _update_bar_status(self) -> None:
        """"Monitoring: 1/3 Detection Areas": how many are watched, of how many there are."""
        if not hasattr(self, "_bar_status"):
            return  # The bar is still being built.
        total = len(self.automations.detections)
        watched = sum(1 for detection in self.automations.detections if id(detection) in self._watched)
        self._bar_status.setText(f"Monitoring: {watched}/{total} Detection Area{'s' if total > 1 else ''}")
        self._bar_status.setStyleSheet(f"font-weight: bold; color: {'#1a5fb4' if watched else '#555555'};")

    def pretend(self, detection: DetectionArea) -> None:
        """Triggers what the detection area triggers, as if the screen had matched its picture."""
        if detection in self.automations.detections and detection.target:
            self._run_target(detection.target, lambda: None)

    def _on_fired(self, detection: DetectionArea) -> None:
        if detection in self.automations.detections and detection.target:
            self.fired.emit(detection)
            self._run_target(detection.target, lambda: self.fire_done.emit(detection))

    def _on_status(
        self, detection: DetectionArea, percent: float | None, waited: float | None, text_found: bool | None
    ) -> None:
        if percent is not None and not self.is_watching(detection):
            return  # A last check that finished just after stopping.
        self._last_percent[id(detection)] = percent
        for widget in self._widgets:
            if widget.detection is detection:
                widget.show_match(percent, text_found)
                widget.wait_bar.set_fraction(waited)
        self.match_changed.emit()

    def last_percent(self, detection: DetectionArea) -> float | None:
        """The match shown last for a detection area while it is watched (None: none yet)."""
        return self._last_percent.get(id(detection)) if self.is_watching(detection) else None

    # -- adding, deleting, picking ---------------------------------------------

    def _on_add(self) -> None:
        detection = self._new_detection()
        widget = next(widget for widget in self._widgets if widget.detection is detection)
        widget.set_area_button.setFocus()
        self._card_stack.setCurrentWidget(widget)

    def _new_detection(self) -> DetectionArea:
        detection = DetectionArea(self.automations.next_detection_name(), wait_ms=WAIT_MS_DEFAULT)
        detection.target = ""  # Nothing chosen yet: its list says "Select...".
        self.automations.detections.append(detection)
        self._add_widget(detection)
        self.refresh_targets()  # Others can now pick this one.
        return detection

    def _add_widget(self, detection: DetectionArea) -> None:
        widget = _DetectionWidget(detection, self)
        self._widgets.append(widget)
        self._card_stack.addWidget(widget)
        self._color_widgets()
        self._refresh_monitoring()  # A new one is on, so the button for all of them can be used.
        self._update_bar_status()
        self.structure_changed.emit()

    def _color_widgets(self) -> None:
        style = card_style()
        for widget in self._widgets:
            # Every card looks the same, so one that already has the style is left alone: setting a style sheet is
            # slow (it is applied to everything inside the card), and this runs for every card added.
            if widget.styleSheet() != style:
                widget.setStyleSheet(style)

    def delete(self, widget: "_DetectionWidget", ask: bool = True) -> None:
        """ask: False when the caller already asked (deleting several at once)."""
        if ask:
            answer = QMessageBox.question(
                self, "Delete Detection Area", f"Delete {widget.detection.name}?\nThis can't be undone.",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, QMessageBox.StandardButton.No,
            )
            if answer != QMessageBox.StandardButton.Yes:
                return
        self._watched.discard(id(widget.detection))
        self.automations.detections.remove(widget.detection)
        self._widgets.remove(widget)
        widget.discard()
        self._color_widgets()
        self._refresh_monitoring()
        self.refresh_targets()
        self.structure_changed.emit()
        self.watch_changed.emit()
        self._add_button.setFocus()

    def duplicate(self, widget: "_DetectionWidget") -> None:
        """A copy of a detection area (with its picture), named as the user chooses (the next free name to begin with)."""
        taken = {item.name for item in self.automations.detections} | {combo.name for combo in self.automations.combos}
        name = ask_copy_name(self, "Duplicate Detection Area", self.automations.next_detection_name(), taken)
        if name is None:
            return
        copy = DetectionArea.from_dict(widget.detection.to_dict())
        copy.name = name
        self.automations.detections.append(copy)
        self._add_widget(copy)
        self.refresh_targets()

    def target_names_for(self, detection: DetectionArea) -> list[str]:
        return self._target_names(detection)

    def pick_area_for(self, detection: DetectionArea) -> None:
        """Drag out the spot to watch; that moment's picture is the one to look for. A spot that is already set
        shows first, and dragging a new one replaces it."""
        initial = None
        if detection.region is not None:
            left, top, right, bottom = detection.region
            initial = QRect(left, top, right - left, bottom - top)
            if is_outside_screens(initial):
                # The old spot is not on any screen now (the screens were changed), so it can't be shown.
                initial = None
                self.message.emit("The previous detection area is outside your current screens.")
        self._pick(lambda region, image: self._set_picture(detection, region, image), initial)

    def _set_picture(self, detection: DetectionArea, region: tuple[int, int, int, int], image: Image.Image) -> None:
        detection.set_picture(region, image)
        for widget in self._widgets:
            if widget.detection is detection:
                widget.show_picture()
        self._update_bar_status()
        self.list_changed.emit()

    def _on_pick_hotkey_pressed(self) -> None:
        self._pick(self._ask_which_detection)

    def _ask_which_detection(self, region: tuple[int, int, int, int], image: Image.Image) -> None:
        dialog = _ChooseDetectionDialog([d.name for d in self.automations.detections], self.window())
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        index = dialog.chosen_index()
        detection = self._new_detection() if index is None else self.automations.detections[index]
        self._set_picture(detection, region, image)

    def _pick(self, on_picked: Callable[[tuple[int, int, int, int], Image.Image], None], initial: QRect | None = None) -> None:
        if self._hotkey_service.is_suspended():
            return  # A picker is already open.
        main_window = self.window()
        self._hotkey_service.suspend_all()
        overlay = AreaSelectorOverlay("Detection Area", initial)
        self._overlay = overlay
        overlay.area_selected.connect(lambda rect: self._on_picked(rect, overlay, main_window, on_picked))
        overlay.cancelled.connect(lambda: self._end_pick(main_window))
        # This app's own window would otherwise be in the picture (unless that option is off).
        self._minimized_for_pick = self._minimize_checkbox.isChecked() and main_window.isVisible()
        if self._minimized_for_pick:
            main_window.showMinimized()
        if self._freeze_checkbox.isChecked():
            QTimer.singleShot(MINIMIZE_SETTLE_MS if self._minimized_for_pick else 0, lambda: self._show_overlay(overlay, frozen=True))
        else:
            self._show_overlay(overlay, frozen=False)

    def _show_overlay(self, overlay: AreaSelectorOverlay, frozen: bool) -> None:
        if frozen:
            overlay.set_frozen(True)
        overlay.show()
        overlay.force_activate()

    def _on_picked(self, rect: QRect, overlay: AreaSelectorOverlay, main_window: QWidget, on_picked) -> None:
        region = (rect.x(), rect.y(), rect.x() + rect.width(), rect.y() + rect.height())
        image = overlay.frozen_image(rect)
        if image is None:
            # Taken before this app's window comes back over it.
            try:
                image = self._capture(region)
            except Exception as error:
                logging.error("Detection areas: couldn't capture the picture: %s", error)
                self._end_pick(main_window)
                return
        self._end_pick(main_window)
        on_picked(region, image)

    def _end_pick(self, main_window: QWidget) -> None:
        self._hotkey_service.resume_all()
        if self._minimized_for_pick:
            main_window.showNormal()
        self._overlay = None

    @property
    def pick_hotkey(self) -> ActionHotkey:
        """The hotkey that opens the area picker."""
        return self._pick_hotkey

    def _on_pick_hotkey_changed(self) -> None:
        self.automations.pick_area_hotkey = self._pick_hotkey.hotkey

    def _on_freeze_changed(self, checked: bool) -> None:
        self.automations.freeze_while_picking = checked

    def _on_minimize_changed(self, checked: bool) -> None:
        self.automations.minimize_while_picking = checked


class _DetectionWidget(QWidget):
    def _name_free(self, new: str) -> bool:
        """Whether the new name can be used: no other detection area or combo has it."""
        automations = self._section.automations
        taken = {item.name for item in automations.detections if item is not self.detection}
        taken |= {combo.name for combo in automations.combos}
        if new.casefold() in {name.casefold() for name in taken}:
            QMessageBox.information(self, "Name in use", f'"{new}" is already the name of something else. Every detection area and combo needs a name of its own.')
            return False
        return True

    def _on_renamed(self, new: str) -> None:
        old, self.detection.name = self.detection.name, new
        if hasattr(self, "_header"):
            self._header.set_name(new)  # Renamed in the list: the name above the card follows.
        self._section.automations.rename_target(old, new)
        self._delete_button.setAccessibleName(f"Delete {new}")
        self._section.refresh_targets()
        self._section.list_changed.emit()

    def __init__(self, detection: DetectionArea, section: DetectionAreasSection) -> None:
        super().__init__(section)
        self.detection = detection
        self._section = section
        name = detection.name
        self.setObjectName(CARD_NAME)
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(*CARD_MARGINS)
        layout.setSpacing(10)

        # Its name, with Rename at the upper right (the name can also be renamed in its tile in the list).
        self._header = CardHeader(name, "detection area", self._name_free, self._on_renamed, self)
        layout.addWidget(self._header)

        # The name is renamed in its tile in the list. The button turns it on or off; it is in the first box
        # below and stays usable while the rest is off.
        self._switch = QPushButton(self)
        show_switch(self._switch, name, "detection area", detection.enabled)
        self._switch.clicked.connect(lambda: self.set_enabled(not self.detection.enabled))
        # One tile for the whole rule: what to watch for, and what happens when it matches.
        watch, watching = make_group("What to watch for", self)
        picture_row = QHBoxLayout()
        self._picture_label = QLabel(self)
        self._picture_label.setFixedHeight(PICTURE_HEIGHT)
        picture_row.addWidget(self._picture_label)
        self.set_area_button = QPushButton("Set Detection Area", self)
        self.set_area_button.setAccessibleName(f"Set Detection Area for {name}")
        self.set_area_button.setAccessibleDescription(
            "Drag over the spot to watch; what's there right now becomes the detection area to look for. "
            "With a spot already set, it shows first, and dragging a new one replaces it"
        )
        self.set_area_button.clicked.connect(lambda: section.pick_area_for(detection))
        picture_row.addWidget(self.set_area_button)
        # The words about the match right now are above the slider, below.
        # The number has a place of its own, as wide as "100%" and lined up on the right, so the words after it
        # ("Match") and everything beside them stay where they are when the number gets another digit.
        self._match_number = QLabel(self)
        self._match_number.setStyleSheet(SECONDARY_TEXT_STYLE)
        self._match_number.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        self._match_number.setFixedWidth(self._match_number.fontMetrics().horizontalAdvance("100%") + 2)
        self._match_label = QLabel(self)
        self._match_label.setStyleSheet(SECONDARY_TEXT_STYLE)
        metrics = self._match_label.fontMetrics()
        self._match_label.setFixedWidth(
            metrics.horizontalAdvance("Match") + 2
        )
        # The light for the text, under the slider: it shows only while the box for text is checked.
        self._text_dot = QLabel(DOT, self)
        # Its size is set from the start (not when it is first shown), so the row has its final height at once and
        # nothing moves down the first time the box is checked.
        self._text_dot.setStyleSheet(f"color: {GREY_DOT}; font-size: {TEXT_DOT_SIZE}px;")
        self._text_light = QWidget(self)
        policy = self._text_light.sizePolicy()
        policy.setRetainSizeWhenHidden(True)  # Its place stays even while hidden, so what is below doesn't move.
        self._text_light.setSizePolicy(policy)
        text_light_row = QHBoxLayout(self._text_light)
        text_light_row.setContentsMargins(0, 0, 0, 0)
        text_light_row.setSpacing(6)
        for words in ("|", "Area has Text:"):
            label = QLabel(words, self._text_light)
            label.setStyleSheet(SECONDARY_TEXT_STYLE)  # The same color as the match words beside them.
            text_light_row.addWidget(label)
        text_light_row.addWidget(self._text_dot)
        # While monitoring and the match has not been reached, the light stays grey and these words say why.
        self._text_waiting = QLabel("(Waiting for % Match)", self._text_light)
        self._text_waiting.setStyleSheet(f"{SECONDARY_TEXT_STYLE} font-size: 11px;")
        text_light_row.addWidget(self._text_waiting)
        text_light_row.addStretch()
        picture_row.addStretch()
        watching.addLayout(picture_row)

        # What it matches right now, and the slider under it.
        # The words sit right over the slider, and the pair a little closer to what is above.
        match_box = QVBoxLayout()
        match_box.setSpacing(0)
        match_box.setContentsMargins(0, -4, 0, 0)
        # The words about the match, and (while the box for text is checked) a bar and the light for the text.
        words_row = QHBoxLayout()
        words_row.setSpacing(8)
        words_row.setSpacing(4)
        words_row.addWidget(self._match_number)
        words_row.addWidget(self._match_label)
        words_row.addWidget(self._text_light)
        words_row.addStretch()
        match_box.addLayout(words_row)
        match_row = QHBoxLayout()
        match_row.setSpacing(6)
        # A slider that moves 5% at a time, drawn like a volume bar: the fill is the match right now, the handle is
        # the match it needs.
        self._match_slider = MatchSlider(MATCH_STEP, self)
        self._match_slider.setRange(MATCH_STEP_MIN, 100 // MATCH_STEP)
        self._match_slider.setSingleStep(1)
        self._match_slider.setPageStep(1)
        self._match_slider.setFixedWidth(160)
        self._match_slider.setValue(round(detection.match_percent / MATCH_STEP))
        self._match_slider.setAccessibleName(f"{name}: Match Percent Needed")
        self._match_slider.setAccessibleDescription(
            "How alike the screen must be to the detection area, in steps of 5 percent. Lower catches more, higher is stricter."
        )
        self._match_slider.valueChanged.connect(self._on_match_changed)
        match_row.addWidget(self._match_slider)
        self._match_value = QLabel(f"{detection.match_percent}% Needed to Trigger", self)
        self._match_value.setMinimumWidth(130)
        match_row.addWidget(self._match_value)
        match_row.addStretch()
        match_box.addLayout(match_row)
        watching.addLayout(match_box)
        self._again_checkbox = QCheckBox("Trigger once each time it matches", self)
        self._again_checkbox.setAccessibleName(f"{name}: Trigger Once Each Time It Matches")
        self._again_checkbox.setAccessibleDescription(
            "On: it triggers once each time it matches, and again only after the match has dropped and come back. Off: it can trigger again while it keeps matching"
        )
        self._again_checkbox.setChecked(detection.again_only_after_gone)
        self._again_checkbox.toggled.connect(self._on_again_changed)
        watching.addWidget(self._again_checkbox)

        self._text_checkbox = QCheckBox("Trigger only if there's Detected Text in the area", self)
        self._text_checkbox.setAccessibleName(f"{name}: Trigger Only If There's Detected Text in the Area")
        self._text_checkbox.setChecked(detection.only_if_text)
        self._text_checkbox.toggled.connect(self._on_text_changed)
        # With a light like the one for the match: green when there is text, red when there is none.
        watching.addWidget(self._text_checkbox)
        # The color the text must be (only with the box above ticked): any color, or one picked by clicking the box.
        # Under it, how far from that color the text may be.
        self._color_row = QWidget(self)
        color_column = QVBoxLayout(self._color_row)
        color_column.setContentsMargins(24, 0, 0, 0)
        color_column.setSpacing(4)
        color_line = QHBoxLayout()
        color_line.addWidget(QLabel("Text color:", self._color_row))
        self._color_box = QPushButton(self._color_row)
        self._color_box.setFixedSize(24, 24)
        self._color_box.setCursor(Qt.CursorShape.PointingHandCursor)
        self._color_box.clicked.connect(self._on_pick_color)
        color_line.addWidget(self._color_box)
        self._color_clear = QPushButton("Any Color", self._color_row)
        self._color_clear.setAccessibleName(f"{name}: Text Can Be Any Color")
        self._color_clear.clicked.connect(self._on_any_color)
        color_line.addWidget(self._color_clear)
        color_line.addStretch()
        color_column.addLayout(color_line)
        tolerance_line = QHBoxLayout()
        tolerance_line.addWidget(QLabel("Tolerance:", self._color_row))
        # A normal slider, in steps of 5 percent.
        self._tolerance_slider = QSlider(Qt.Orientation.Horizontal, self._color_row)
        self._tolerance_slider.setRange(0, 100 // TOLERANCE_STEP)
        self._tolerance_slider.setSingleStep(1)
        self._tolerance_slider.setPageStep(1)
        self._tolerance_slider.setFixedWidth(160)
        self._tolerance_slider.setValue(round(detection.color_tolerance / TOLERANCE_STEP))
        self._tolerance_slider.setAccessibleName(f"{name}: Text Color Tolerance")
        self._tolerance_slider.setAccessibleDescription(
            "How far from the chosen color the text may be, in steps of 5 percent. Higher accepts more shades"
        )
        self._tolerance_slider.valueChanged.connect(self._on_tolerance_changed)
        tolerance_line.addWidget(self._tolerance_slider)
        self._tolerance_value = QLabel(self._color_row)
        self._tolerance_value.setMinimumWidth(48)
        tolerance_line.addWidget(self._tolerance_value)
        tolerance_line.addStretch()
        color_column.addLayout(tolerance_line)
        watching.addWidget(self._color_row)
        self._show_text_color()
        self._show_text_color()
        self._front_checkbox = QCheckBox("Only Watch While the Chosen Program Is in Front", self)
        self._front_checkbox.setAccessibleName(f"{name}: Only Watch While the Chosen Program Is in Front")
        self._front_checkbox.setChecked(detection.only_when_in_front)
        self._front_checkbox.toggled.connect(self._on_front_changed)
        self._front_cover = DisabledCover(self._front_checkbox, self._front_off_message, "Not Available Now")
        watching.addWidget(self._front_checkbox)

        # When it matches: how long to wait, then what to trigger.
        watching.addSpacing(6)
        when_title = QLabel("When it matches:", self)
        when_title.setStyleSheet("font-weight: bold; font-size: 13px; border: none; background: transparent;")
        watching.addWidget(when_title)
        wait_row = QHBoxLayout()
        wait_row.addWidget(QLabel("Wait", self))
        self._wait_spinbox = QSpinBox(self)
        self._wait_spinbox.setRange(0, WAIT_MS_MAX)
        self._wait_spinbox.setSingleStep(100)
        self._wait_spinbox.setValue(detection.wait_ms)
        self._wait_spinbox.setAccessibleName(f"{name}: Wait in Milliseconds Before Triggering")
        self._wait_spinbox.setAccessibleDescription("1000 milliseconds is 1 second")
        self._wait_spinbox.valueChanged.connect(self._on_wait_changed)
        wait_row.addWidget(self._wait_spinbox)
        wait_row.addWidget(QLabel("ms", self))
        self.wait_bar = WaitBar(self)
        wait_row.addWidget(self.wait_bar)
        hint = QLabel("(1000ms = 1s)", self)
        hint.setStyleSheet(SECONDARY_TEXT_STYLE)
        wait_row.addWidget(hint)
        wait_row.addStretch()
        watching.addLayout(wait_row)

        trigger_row = QHBoxLayout()
        trigger_row.addWidget(QLabel("Trigger:", self))
        self._target_combo = QComboBox(self)
        self._target_combo.setMinimumWidth(180)
        self._target_combo.setAccessibleName(f"{name}: When It Matches, Trigger")
        self.fill_targets()
        self._target_combo.currentIndexChanged.connect(self._on_target_changed)
        trigger_row.addWidget(self._target_combo)
        trigger_row.addStretch()
        watching.addLayout(trigger_row)

        cooldown_row = QHBoxLayout()
        cooldown_row.addWidget(QLabel("Don't trigger again for", self))
        self._cooldown_spinbox = QSpinBox(self)
        self._cooldown_spinbox.setRange(0, 86_400)
        self._cooldown_spinbox.setSuffix(" s")
        self._cooldown_spinbox.setValue(detection.cooldown_seconds)
        self._cooldown_spinbox.setAccessibleName(f"{name}: Seconds Before It Can Trigger Again")
        self._cooldown_spinbox.setAccessibleDescription("0 means no limit. It still triggers only once for each time the screen matches the detection area")
        self._cooldown_spinbox.valueChanged.connect(self._on_cooldown_changed)
        # With "trigger again only after it is gone" off, this is the time between two triggers, so it can't be 0.
        self._cooldown_spinbox.setMinimum(0 if detection.again_only_after_gone else 1)
        cooldown_row.addWidget(self._cooldown_spinbox)
        cooldown_hint = QLabel("(0 = no limit)", self)
        cooldown_hint.setStyleSheet(SECONDARY_TEXT_STYLE)
        cooldown_row.addWidget(cooldown_hint)
        cooldown_row.addStretch()
        watching.addLayout(cooldown_row)

        # What is switched off while the detection area is disabled (the buttons for picture and name stay).
        self._settings_widgets = [
            self._match_slider,
            self._text_checkbox,
            self._color_box,
            self._color_clear,
            self._tolerance_slider,
            self._target_combo,
            self._wait_spinbox,
            self._cooldown_spinbox,
            self._front_checkbox,
            self._again_checkbox,
        ]

        # The bottom of the tile: triggering it by hand on the left, and Duplicate and Delete on the right.
        bottom = QHBoxLayout()
        duplicate_button = QPushButton("Duplicate", self)
        duplicate_button.setAccessibleName(f"Duplicate {name}")
        duplicate_button.setAccessibleDescription("Make a copy of this detection area, with all its settings")
        duplicate_button.clicked.connect(lambda: section.duplicate(self))
        bottom.addWidget(duplicate_button)
        bottom.addWidget(self._switch)  # Disable / Enable, next to Duplicate. It stays usable while the rest is off.
        delete_button = QPushButton("Delete this detection area", self)
        delete_button.setStyleSheet(DANGER_BUTTON_STYLE)
        self._delete_button = delete_button
        delete_button.setAccessibleName(f"Delete {name}")
        delete_button.clicked.connect(lambda: section.delete(self))
        bottom.addWidget(delete_button)
        bottom.addStretch()
        # Only while monitoring is on: trigger what it triggers now, without waiting for the picture.
        self._pretend_button = QPushButton("Manual Trigger", self)
        self._pretend_button.setAccessibleDescription("Trigger what this detection area triggers now, without waiting for a match")
        self._pretend_button.clicked.connect(lambda: section.pretend(detection))
        bottom.addWidget(self._pretend_button)
        watching.addSpacing(4)
        watching.addLayout(bottom)
        layout.addWidget(watch)
        layout.addStretch(1)  # Spare room goes under the card's content.

        self._text_dot_color = GREY_DOT
        self.show_picture()
        self.show_match(None)
        self.show_program_dependent()
        self.show_monitoring(section.is_watching(detection))
        self._apply_enabled(detection.enabled)

    def show_monitoring(self, running: bool) -> None:
        """Triggering it by hand only makes sense while monitoring is on."""
        self._pretend_button.setVisible(running)
        if running != getattr(self, "_was_watching", None):
            self._was_watching = running
            self.show_match(None)  # The lights go to what they show at the start (or at the end) of monitoring.

    def _apply_enabled(self, enabled: bool) -> None:
        for widget in self._settings_widgets:
            widget.setEnabled(enabled)
        if enabled:
            self.show_program_dependent()
            self._show_text_color()  # "Any Color" and the tolerance follow whether a color is picked.

    def _front_off_message(self) -> str:
        """Why the "program in front" box is greyed out now."""
        if not self.detection.enabled:
            return f"This detection area is {bold('disabled')}. Press {bold('Enable')} on this card first."
        return f"Select a program first, with {bold('Start monitoring when this program runs')} above."

    def show_program_dependent(self) -> None:
        """The "program in front" box needs a program chosen for monitoring."""
        program = self._section.automations.auto_monitor_program
        self._front_checkbox.setEnabled(bool(program))
        self._front_checkbox.setToolTip(
            f"Only while {program} is the program in front" if program else "Choose a program above first"
        )

    def show_picture(self) -> None:
        picture = self.detection.picture
        self.set_area_button.setText("Set Detection Area" if picture is None else "Change Detection Area")
        if picture is None:
            # An empty square that says the area is not set.
            self._picture_label.clear()
            self._picture_label.setText("Area\nnot set")
            self._picture_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
            self._picture_label.setFixedSize(EMPTY_SQUARE, EMPTY_SQUARE)
            self._picture_label.setStyleSheet(
                "color: #555555; font-size: 11px; border: 1px solid #9aa7b5; background-color: #f2f5f8;"
            )
            self._picture_label.setAccessibleName(f"{self.detection.name}: area not set")
            return
        self._picture_label.setStyleSheet("")
        self._picture_label.setMinimumWidth(0)
        self._picture_label.setMaximumWidth(16777215)
        self._picture_label.setFixedHeight(PICTURE_HEIGHT)
        pixmap = pil_to_qpixmap(picture).scaledToHeight(PICTURE_HEIGHT, Qt.TransformationMode.SmoothTransformation)
        self._picture_label.setPixmap(pixmap)
        self._picture_label.setAccessibleName(
            f"{self.detection.name}: detection area set, {picture.width} by {picture.height} pixels"
        )

    def show_match(self, percent: float | None, text_found: bool | None = None) -> None:
        if percent is None:
            number = "0%"
            text = "Match"
            color = GREY_DOT
            self._matched = False
        else:
            needed = self.detection.match_percent
            number = f"{percent:.0f}%"
            text = "Match"
            # The same rule the watching uses, so what the bar shows is what will happen (and it doesn't flicker
            # between green and yellow while the match hovers right at the percent needed).
            self._matched = reaches(percent, needed, holding=getattr(self, "_matched", False))
            color = GREEN_DOT if self._matched else YELLOW_DOT if percent >= needed - CLOSE_PERCENT else RED_DOT
        if self._match_number.text() != number:
            self._match_number.setText(number)
        if self._match_label.text() != text:
            self._match_label.setText(text)
        self._match_slider.set_current(percent, color)
        # The text light only matters when the area needs text.
        needs_text = self.detection.only_if_text
        if needs_text != self._text_light.isVisibleTo(self):
            self._text_light.setVisible(needs_text)
        if needs_text:
            # Grey until it has looked (not monitoring, or the match is not reached yet), then green or red.
            watching = self._section.is_watching(self.detection)
            text_color = GREY_DOT if text_found is None else GREEN_DOT if text_found else RED_DOT
            self._text_waiting.setVisible(watching and text_found is None)
            if text_color != self._text_dot_color:
                self._text_dot_color = text_color
                self._text_dot.setStyleSheet(f"color: {text_color}; font-size: {TEXT_DOT_SIZE}px;")
                self._text_dot.setToolTip("Green: there is text. Red: no text. Grey: not looked at yet.")

    def fill_targets(self) -> None:
        names = self._section.target_names_for(self.detection)
        target = self.detection.target
        automations = self._section.automations
        own = {d.name for d in automations.detections} | {c.name for c in automations.combos}
        fill_target_combo(self._target_combo, names, own, target, MISSING_SUFFIX)

    def discard(self) -> None:
        self.setParent(None)
        self.deleteLater()

    def _on_target_changed(self) -> None:
        self.detection.target = self._target_combo.currentData() or ""
        self._section.list_changed.emit()

    def _on_match_changed(self, steps: int) -> None:
        self.detection.match_percent = steps * MATCH_STEP
        self._match_value.setText(f"{self.detection.match_percent}% Needed to Trigger")

    def _on_wait_changed(self, value: int) -> None:
        self.detection.wait_ms = value
        self._section.list_changed.emit()  # Its tile shows the timer symbol while a time is set.

    def _show_text_color(self) -> None:
        """The rows for the text color show while the box for text is ticked; "Any Color" and the tolerance only
        matter once a color is picked."""
        detection = self.detection
        self._color_row.setVisible(detection.only_if_text)
        color = detection.text_color
        if color:
            self._color_box.setStyleSheet(
                f"QPushButton {{ background-color: {color}; border: 1px solid #555555; }}"
                "QPushButton:focus { border: 2px solid #000000; }"
            )
            self._color_box.setText("")
        else:
            self._color_box.setStyleSheet(
                "QPushButton { background-color: #f2f2f2; color: #555555; border: 1px dashed #888888; }"
                "QPushButton:focus { border: 2px solid #000000; }"
            )
            self._color_box.setText("")
        self._color_box.setAccessibleName(f"{detection.name}: Text Color, {color or 'any color'}")
        self._color_box.setAccessibleDescription("Click to pick the color the text must be")
        self._color_box.setToolTip(f"Text color: {color or 'any color'}. Click to pick another")
        self._tolerance_value.setText(f"{detection.color_tolerance}%")
        self._color_clear.setEnabled(bool(color) and detection.enabled)
        self._tolerance_slider.setEnabled(bool(color) and detection.enabled)

    def _on_pick_color(self) -> None:
        initial = QColor(self.detection.text_color) if self.detection.text_color else QColor("#ffffff")
        color = QColorDialog.getColor(initial, self.window(), "Text Color")
        if color.isValid():
            self.detection.text_color = color.name().upper()
            self._show_text_color()

    def _on_any_color(self) -> None:
        self._color_box.setFocus()  # The button that is about to be greyed out can't keep the focus.
        self.detection.text_color = ""
        self._show_text_color()

    def _on_tolerance_changed(self, steps: int) -> None:
        self.detection.color_tolerance = steps * TOLERANCE_STEP
        self._tolerance_value.setText(f"{self.detection.color_tolerance}%")

    def _on_text_changed(self, checked: bool) -> None:
        self.detection.only_if_text = checked
        self._show_text_color()
        self._text_light.setVisible(checked)
        if checked and not self._section.is_watching(self.detection):
            self.show_match(None)  # The light gets its color (grey, as nothing is being watched).

    def set_enabled(self, enabled: bool) -> None:
        """Turns the detection area on or off (off: monitoring leaves it alone; nothing is deleted)."""
        self.detection.enabled = enabled
        show_switch(self._switch, self.detection.name, "detection area", enabled)
        self._apply_enabled(enabled)
        self._section._refresh_monitoring()  # The button for all of them follows.
        self._section.list_changed.emit()

    def _on_again_changed(self, checked: bool) -> None:
        self.detection.again_only_after_gone = checked
        self._cooldown_spinbox.setMinimum(0 if checked else 1)

    def _on_cooldown_changed(self, value: int) -> None:
        self.detection.cooldown_seconds = value
        self._section.list_changed.emit()

    def _on_front_changed(self, checked: bool) -> None:
        self.detection.only_when_in_front = checked


class _ProgramDialog(QDialog):
    """Choosing the program monitoring follows: the ones on the taskbar now in a list, or Browse for its file."""

    def __init__(self, programs: list[str], current: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Select a Program")
        self.chosen = ""
        layout = QVBoxLayout(self)
        layout.addWidget(
            QLabel("The programs on the taskbar now:" if programs else "No programs with a window on the taskbar were found. Use Browse.", self)
        )
        self._list = QListWidget(self)
        self._list.setAccessibleName("Programs on the taskbar")
        for name in programs:
            self._list.addItem(name)
        match = next((row for row, name in enumerate(programs) if name.lower() == current.lower()), 0 if programs else -1)
        if match >= 0:
            self._list.setCurrentRow(match)
        self._list.itemDoubleClicked.connect(lambda _item: self.accept())
        self._list.setMinimumSize(320, 220)
        layout.addWidget(self._list)
        buttons = QHBoxLayout()
        buttons.addStretch()
        self._ok = QPushButton("OK", self)
        self._ok.setDefault(True)
        self._ok.setEnabled(bool(programs))
        self._ok.clicked.connect(self.accept)
        buttons.addWidget(self._ok)
        browse = QPushButton("Browse...", self)
        browse.setAccessibleDescription("Choose the program's file on this computer")
        browse.clicked.connect(self._browse)
        buttons.addWidget(browse)
        cancel = QPushButton("Cancel", self)
        cancel.clicked.connect(self.reject)
        buttons.addWidget(cancel)
        layout.addLayout(buttons)

    def _browse(self) -> None:
        path, _filter = QFileDialog.getOpenFileName(self, "Choose the Program", "", "Programs (*.exe);;All files (*)")
        if path:
            self.chosen = os.path.basename(path)
            super().accept()

    def accept(self) -> None:
        item = self._list.currentItem()
        if item is not None:
            self.chosen = item.text()
        super().accept()


class _ChooseDetectionDialog(QDialog):
    """After the Pick Area hotkey: which detection area gets the spot."""

    def __init__(self, names: list[str], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Use This Area For")
        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("Which detection area should watch this spot?", self))
        self._group = QButtonGroup(self)
        self._buttons: list[QRadioButton] = []
        for name in names + ["New Detection Area"]:
            button = QRadioButton(name, self)
            self._group.addButton(button)
            self._buttons.append(button)
            layout.addWidget(button)
        self._buttons[0].setChecked(True)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, self)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        self._buttons[0].setFocus()

    def chosen_index(self) -> int | None:
        """The chosen detection area's index, or None for a new one."""
        index = next(i for i, button in enumerate(self._buttons) if button.isChecked())
        return None if index == len(self._buttons) - 1 else index


def _announce(widget: QWidget, text: str) -> None:
    """Have screen readers say text, without moving focus."""
    QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(widget, text))

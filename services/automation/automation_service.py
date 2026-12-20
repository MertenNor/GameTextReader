"""Automations: Area Combos (one hotkey reads several things in order)
and Detection Areas (see detection_service.py), kept together per layout.
No Qt/UI code here: the caller hands ComboRunner three plain functions,
one to wait (schedule), one to ask whether speech is still playing, and
one to start a step's target, and every way of starting a combo (its
hotkey, a detection area, another combo) goes through ComboRunner.start().

Each layout has its own automations, saved inside the layout file.
"""
from collections.abc import Callable
from dataclasses import asdict, dataclass, field

from services.automation.detection_service import DetectionArea, detections_from_previous_version, previous_version_name

# The two kinds of step in a combo: reading an area (or another combo), and waiting.
KIND_AREA = "area"
KIND_TIMER = "timer"

WAIT_MS_MAX = 600_000
# How often a running combo checks whether a step's speech has finished.
SPEECH_CHECK_MS = 100
# A step whose speech still hasn't finished after this long is moved past
# anyway, so a stuck speech engine can't hold a combo forever.
SPEECH_WAIT_MAX_MS = 120_000


@dataclass
class ComboStep:
    """One line of a combo: it reads something (kind "area"), or waits (kind "timer"). The order of the lines is the
    order they run in, so a wait before or after a read is just a timer line before or after it."""

    kind: str = KIND_AREA
    # Kind "area": name of what to read: a Read Area, Quick Read Area, Detection Area or another combo.
    target: str = ""
    # Kind "timer": how long to wait, in milliseconds.
    wait_ms: int = 0


def steps_from_dicts(items: list[dict]) -> list[ComboStep]:
    """Steps as they were saved. One saved before timers were lines of their own had a wait with its read, before
    or after it: that becomes a timer line before or after the read."""
    steps: list[ComboStep] = []
    for item in items:
        kind = item.get("kind")
        if kind == KIND_TIMER:
            steps.append(ComboStep(kind=KIND_TIMER, wait_ms=_clamp_wait(item.get("wait_ms"))))
        elif kind == KIND_AREA:
            steps.append(ComboStep(target=str(item.get("target", ""))))
        else:
            wait = _clamp_wait(item.get("wait_ms"))
            before = item.get("wait_when") == "before"
            if wait and before:
                steps.append(ComboStep(kind=KIND_TIMER, wait_ms=wait))
            steps.append(ComboStep(target=str(item.get("target", ""))))
            if wait and not before:
                steps.append(ComboStep(kind=KIND_TIMER, wait_ms=wait))
    return steps


@dataclass
class AreaCombo:
    name: str
    hotkey: str | None = None
    steps: list[ComboStep] = field(default_factory=list)
    # Off: its hotkey does nothing and it isn't repeated (nothing is deleted).
    enabled: bool = True
    # It runs by itself every this many seconds (0: it doesn't repeat, and runs only when asked).
    repeat_seconds: int = 0
    # On: every area step is captured at the moment the combo starts (within a fraction of a second), and the
    # pictures are then read in the set order. Off: each area is captured at its own turn.
    capture_first: bool = False


class Automations:
    """The current layout's automations."""

    def __init__(self) -> None:
        self.combos: list[AreaCombo] = []
        self.detections: list[DetectionArea] = []
        # A hotkey that opens the picker for a detection area's spot.
        self.pick_area_hotkey: str | None = None
        self.freeze_while_picking = False
        # This app's own window is minimized while a detection area's spot is picked, so it isn't in the picture.
        self.minimize_while_picking = True
        # Monitoring starts by itself when this program runs (its file name, like "game.exe"), this many seconds
        # after it started, and stops when it closes. Kept in the layout: a layout is for one game.
        self.auto_monitor = False
        self.auto_monitor_program = ""
        self.auto_monitor_wait_seconds = 10
        self.auto_monitor_stop_on_close = True

    def to_dict(self) -> dict:
        return {
            "area_combos": [asdict(combo) for combo in self.combos],
            "detection_areas": [detection.to_dict() for detection in self.detections],
            "pick_area_hotkey": self.pick_area_hotkey,
            "freeze_while_picking": self.freeze_while_picking,
            "minimize_while_picking": self.minimize_while_picking,
            "auto_monitor": self.auto_monitor,
            "auto_monitor_program": self.auto_monitor_program,
            "auto_monitor_wait_seconds": self.auto_monitor_wait_seconds,
            "auto_monitor_stop_on_close": self.auto_monitor_stop_on_close,
        }

    def load_dict(self, data: dict | None) -> None:
        data = data or {}
        self.detections = [DetectionArea.from_dict(item) for item in data.get("detection_areas", [])]
        self.pick_area_hotkey = data.get("pick_area_hotkey")
        self.freeze_while_picking = bool(data.get("freeze_while_picking", False))
        self.minimize_while_picking = bool(data.get("minimize_while_picking", True))
        self.auto_monitor = bool(data.get("auto_monitor", False))
        self.auto_monitor_program = str(data.get("auto_monitor_program", ""))
        self.auto_monitor_wait_seconds = max(0, min(3600, int(data.get("auto_monitor_wait_seconds", 10))))
        self.auto_monitor_stop_on_close = bool(data.get("auto_monitor_stop_on_close", True))
        self.combos = []
        for combo_data in data.get("area_combos", []):
            steps = steps_from_dicts(combo_data.get("steps", []))
            self.combos.append(
                AreaCombo(
                    str(combo_data.get("name", "")),
                    combo_data.get("hotkey"),
                    steps,
                    enabled=bool(combo_data.get("enabled", True)),
                    repeat_seconds=max(0, min(86_400, int(combo_data.get("repeat_seconds", 0)))),
                    capture_first=bool(combo_data.get("capture_first", False)),
                )
            )

    def next_combo_name(self) -> str:
        """"Combo A", "Combo B"... the first one not in use."""
        return _next_name("Combo", {combo.name for combo in self.combos})

    def next_detection_name(self) -> str:
        return _next_name("Detection", {detection.name for detection in self.detections})

    def target_names(self) -> list[str]:
        """Every combo and detection area, as names a step or detection
        area can read."""
        return [combo.name for combo in self.combos] + [detection.name for detection in self.detections]

    def rename_target(self, old: str, new: str) -> None:
        """An area was renamed: steps that read it follow the new name."""
        for combo in self.combos:
            for step in combo.steps:
                if step.target == old:
                    step.target = new
        for detection in self.detections:
            if detection.target == old:
                detection.target = new


def automations_from_previous_version(
    data: dict | None,
    normalize_hotkey: Callable[[str], str],
    layout_path: str,
    pictures_dirs: list[str],
) -> dict:
    """A previous version's "automations" layout section, in to_dict()'s
    shape. normalize_hotkey converts its hotkey spelling; layout_path and
    pictures_dirs are where to find its detection pictures (see
    detections_from_previous_version)."""
    data = data or {}
    top = data.get("top_level_settings", {})
    combos = []
    for combo in data.get("hotkey_combos", []):
        combos.append({
            "name": previous_version_name(combo.get("name") or f"Area Combo {_letters(len(combos))}"),
            "hotkey": normalize_hotkey(combo["hotkey"]) if combo.get("hotkey") else None,
            "steps": [
                {
                    "target": previous_version_name(step.get("area_name", "")),
                    "wait_ms": step.get("timer_ms", 0),
                    "wait_when": "before" if step.get("delay_before") else "after",
                }
                for step in combo.get("areas", [])
            ],
        })
    pick_hotkey = top.get("detection_area_hotkey")
    return {
        "area_combos": combos,
        "detection_areas": detections_from_previous_version(data, layout_path, pictures_dirs),
        "pick_area_hotkey": normalize_hotkey(pick_hotkey) if pick_hotkey else None,
        "freeze_while_picking": bool(top.get("freeze_screen", False)),
    }


class ComboRunner:
    """Runs combos one step at a time, on the caller's thread.

    schedule(delay_ms, fn): call fn after delay_ms.
    is_speaking(): whether speech is still playing (paused counts).
    run_target(name, on_done): start reading name; call on_done() once its
        read has finished (spoken, found nothing, failed or was cancelled).
        Returns False if there's nothing by that name to run.
    on_progress(combo, text): optional, told what a combo is doing, e.g.
        "Step 2 of 3", or "" once it's done.
    capture_picture(name): for a combo with capture_first, the picture of
        the area by that name taken right now, or None if it can't be taken
        ahead (it is then captured at its own turn).
    read_picture(name, picture, on_done): like run_target, but reads a
        picture captured ahead.
    """

    def __init__(
        self,
        schedule: Callable[[int, Callable[[], None]], None],
        is_speaking: Callable[[], bool],
        run_target: Callable[[str, Callable[[], None]], bool],
        on_progress: Callable[[AreaCombo, str], None] | None = None,
        capture_picture: Callable[[str], object | None] | None = None,
        read_picture: Callable[[str, object, Callable[[], None]], bool] | None = None,
    ) -> None:
        self._capture_picture = capture_picture
        self._read_picture = read_picture
        self._schedule = schedule
        self._is_speaking = is_speaking
        self._run_target = run_target
        self._on_progress = on_progress or (lambda combo, text: None)
        # Running combos: id(combo) -> its _Run.
        self._running: dict[int, _Run] = {}

    def is_running(self, combo: AreaCombo) -> bool:
        return id(combo) in self._running

    def start(self, combo: AreaCombo, on_finished: Callable[[], None] | None = None) -> bool:
        """Start combo, unless it's already running or has no steps.
        on_finished: called when it's done (or stopped)."""
        if self.is_running(combo) or not combo.steps:
            return False
        run = _Run(combo, list(combo.steps), on_finished)
        if combo.capture_first and self._capture_picture is not None:
            # Every area is captured now, one right after the other, before the first one is read.
            for index, step in enumerate(run.steps):
                if step.kind == KIND_AREA:
                    picture = self._capture_picture(step.target)
                    if picture is not None:
                        run.pictures[index] = picture
        self._running[id(combo)] = run
        self._next_step(run)
        return True

    def stop(self, combo: AreaCombo) -> None:
        run = self._running.get(id(combo))
        if run is not None:
            self._finish(run)

    def stop_all(self) -> None:
        """Stop every running combo, e.g. for Stop Reading. Steps already
        being read finish on their own; nothing after them starts."""
        for run in list(self._running.values()):
            self._finish(run)

    # -- one step at a time -----------------------------------------------

    def _next_step(self, run: "_Run") -> None:
        if run.stopped:
            return
        if run.index >= len(run.steps):
            self._finish(run)
            return
        step = run.steps[run.index]
        self._on_progress(run.combo, f"Step {run.index + 1} of {len(run.steps)}")
        token = run.index
        if step.kind == KIND_TIMER:
            if step.wait_ms > 0:
                self._schedule(step.wait_ms, lambda: self._advance(run, token))
            else:
                self._advance(run, token)
            return
        done = lambda: self._on_step_read(run, token)  # noqa: E731
        picture = run.pictures.get(token)
        if picture is not None and self._read_picture is not None:
            started = self._read_picture(step.target, picture, done)
        else:
            started = self._run_target(step.target, done)
        if not started:
            self._advance(run, token)  # Nothing by that name anymore: skip it.

    def _on_step_read(self, run: "_Run", token: int) -> None:
        if run.stopped or run.index != token:
            return
        self._wait_for_speech(run, token, waited_ms=0)

    def _wait_for_speech(self, run: "_Run", token: int, waited_ms: int) -> None:
        if run.stopped or run.index != token:
            return
        if waited_ms < SPEECH_WAIT_MAX_MS and self._is_speaking():
            self._schedule(SPEECH_CHECK_MS, lambda: self._wait_for_speech(run, token, waited_ms + SPEECH_CHECK_MS))
            return
        self._advance(run, token)

    def _advance(self, run: "_Run", token: int) -> None:
        if run.stopped or run.index != token:
            return
        run.index += 1
        self._next_step(run)

    def _finish(self, run: "_Run") -> None:
        if run.stopped:
            return
        run.stopped = True
        self._running.pop(id(run.combo), None)
        self._on_progress(run.combo, "")
        if run.on_finished is not None:
            run.on_finished()


@dataclass
class _Run:
    combo: AreaCombo
    # A copy, so editing the combo while it runs doesn't shift its steps.
    steps: list[ComboStep]
    on_finished: Callable[[], None] | None
    index: int = 0
    stopped: bool = False
    # Pictures captured ahead (step index -> picture), for a combo with capture_first.
    pictures: dict[int, object] = field(default_factory=dict)


def _next_name(prefix: str, used: set[str]) -> str:
    """"<prefix> A", "<prefix> B"... the first one not in used."""
    index = 0
    while f"{prefix} {_letters(index)}" in used:
        index += 1
    return f"{prefix} {_letters(index)}"


def _clamp_wait(value) -> int:
    try:
        return max(0, min(WAIT_MS_MAX, int(value)))
    except (TypeError, ValueError):
        return 0


def _letters(index: int) -> str:
    """0 -> "A", 25 -> "Z", 26 -> "AA"..."""
    letters = ""
    index += 1
    while index:
        index, remainder = divmod(index - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters

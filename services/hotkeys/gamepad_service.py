"""Game controller buttons as hotkeys. No Qt/UI code here: callers hand this a hotkey string like "pad south" or
"pad lb+pad south" and a plain callback, or ask to be told which buttons are held.

It talks to Windows' own controller interfaces (XInput for Xbox-style controllers, and the older joystick
interface for PlayStation and other controllers), so no extra package is needed. Buttons are named by where they
are on the controller (south is the bottom face button: A on an Xbox controller, Cross on a PlayStation one), so
a saved hotkey works on either, and is shown with the names of the controller that is in use.

Callbacks run on this service's own polling thread, not the Qt main thread (like the keyboard hotkeys').
"""
import ctypes
import logging
import sys
import threading
import time
from collections.abc import Callable
from ctypes import wintypes

PREFIX = "pad "

# The buttons, in the order a combo is written.
BUTTONS = (
    "lb", "rb", "lt", "rt", "south", "east", "west", "north", "back", "start", "ls", "rs", "guide", "touchpad",
    "up", "down", "left", "right",
)

XBOX, PLAYSTATION, GENERIC = "xbox", "playstation", "generic"
# What each button is called on each kind of controller.
NAMES = {
    XBOX: {
        "south": "A", "east": "B", "west": "X", "north": "Y", "lb": "LB", "rb": "RB", "lt": "LT", "rt": "RT",
        "back": "View", "start": "Menu", "ls": "LS", "rs": "RS", "guide": "Xbox", "touchpad": "Touchpad",
        "up": "D-pad Up", "down": "D-pad Down", "left": "D-pad Left", "right": "D-pad Right",
    },
    PLAYSTATION: {
        "south": "Cross", "east": "Circle", "west": "Square", "north": "Triangle", "lb": "L1", "rb": "R1",
        "lt": "L2", "rt": "R2", "back": "Share", "start": "Options", "ls": "L3", "rs": "R3", "guide": "PS",
        "touchpad": "Touchpad", "up": "D-pad Up", "down": "D-pad Down", "left": "D-pad Left", "right": "D-pad Right",
    },
}
NAMES[GENERIC] = NAMES[XBOX]
# The setting's choices.
STYLE_AUTO = "auto"

_POLL_SECONDS = 0.008
# A controller that isn't there is looked for this often (asking is slow, so not every poll).
_LOOK_SECONDS = 2.0
_TRIGGER_THRESHOLD = 128
_MICROSOFT, _SONY = 0x045E, 0x054C
_DEBOUNCE_SECONDS = 0.3


def is_pad_hotkey(hotkey: str) -> bool:
    return hotkey.startswith(PREFIX)


def buttons_of(hotkey: str) -> frozenset[str]:
    """The buttons named by a controller hotkey ("pad lb+pad south")."""
    return frozenset(part.removeprefix(PREFIX) for part in hotkey.split("+") if part.startswith(PREFIX))


def combo_string(held: frozenset[str] | set[str]) -> str:
    return "+".join(PREFIX + name for name in BUTTONS if name in held)


def display_name(button: str, kind: str = XBOX) -> str:
    return NAMES.get(kind, NAMES[XBOX]).get(button, button)


# -- reading the controllers ---------------------------------------------------------------------------------

_XINPUT_BUTTONS = {
    0x0001: "up", 0x0002: "down", 0x0004: "left", 0x0008: "right", 0x0010: "start", 0x0020: "back",
    0x0040: "ls", 0x0080: "rs", 0x0100: "lb", 0x0200: "rb", 0x0400: "guide",
    0x1000: "south", 0x2000: "east", 0x4000: "west", 0x8000: "north",
}
# Button number (from 0) on the older joystick interface: PlayStation controllers, then others.
_SONY_BUTTONS = {
    0: "west", 1: "south", 2: "east", 3: "north", 4: "lb", 5: "rb", 6: "lt", 7: "rt", 8: "back", 9: "start",
    10: "ls", 11: "rs", 12: "guide", 13: "touchpad",
}
_GENERIC_BUTTONS = {
    0: "south", 1: "east", 2: "west", 3: "north", 4: "lb", 5: "rb", 6: "back", 7: "start", 8: "ls", 9: "rs",
}


if sys.platform == "win32":

    class _XInputGamepad(ctypes.Structure):
        _fields_ = [
            ("buttons", wintypes.WORD), ("left_trigger", ctypes.c_ubyte), ("right_trigger", ctypes.c_ubyte),
            ("thumb_lx", ctypes.c_short), ("thumb_ly", ctypes.c_short),
            ("thumb_rx", ctypes.c_short), ("thumb_ry", ctypes.c_short),
        ]

    class _XInputState(ctypes.Structure):
        _fields_ = [("packet", wintypes.DWORD), ("gamepad", _XInputGamepad)]

    class _JoyInfo(ctypes.Structure):
        _fields_ = [("size", wintypes.DWORD), ("flags", wintypes.DWORD)] + [
            (name, wintypes.DWORD)
            for name in ("x", "y", "z", "r", "u", "v", "buttons", "button_count", "pov", "reserved1", "reserved2")
        ]

    class _JoyCaps(ctypes.Structure):
        _fields_ = [("mid", wintypes.WORD), ("pid", wintypes.WORD), ("name", ctypes.c_wchar * 32)] + [
            (f"field{i}", wintypes.UINT) for i in range(1, 20)
        ] + [("registry_key", ctypes.c_wchar * 32), ("driver", ctypes.c_wchar * 260)]


def _load_xinput():
    for name in ("xinput1_4", "xinput1_3", "xinput9_1_0"):
        try:
            return ctypes.WinDLL(name)
        except OSError:
            logging.getLogger(__name__).debug("Ignored an error (gamepad_service.py line 116)", exc_info=True)
            continue
    return None


def _pov_buttons(pov: int) -> set[str]:
    """The d-pad directions held, from a hat's angle in hundredths of a degree (65535 or more is centred)."""
    if pov >= 36000 or pov == 0xFFFF:
        return set()
    angle = pov / 100
    held = set()
    if angle >= 315 or angle <= 45:
        held.add("up")
    if 45 <= angle <= 135:
        held.add("right")
    if 135 <= angle <= 225:
        held.add("down")
    if 225 <= angle <= 315:
        held.add("left")
    return held


class GamepadService:
    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._hotkeys: dict[str, tuple[frozenset[str], Callable[[], None]]] = {}
        self._watchers: list[Callable[[frozenset[str]], None]] = []
        self._capture: Callable[[frozenset[str], frozenset[str]], None] | None = None
        self._thread: threading.Thread | None = None
        self._held: frozenset[str] = frozenset()
        # What kind of controller was used last, and the look the user asked for (auto: the kind in use).
        self._kind = XBOX
        self.style_setting = STYLE_AUTO
        self._last_fired: dict[str, float] = {}
        self._xinput = None
        self._winmm = None
        self._joy_devices: list[tuple[int, bool]] = []
        self._joy_next_scan = 0.0
        self.suspended = False

    # -- what it looks like ---------------------------------------------------------------------------------------

    def style(self) -> str:
        """The kind of controller buttons are shown as (xbox or playstation)."""
        if self.style_setting in (XBOX, PLAYSTATION):
            return self.style_setting
        return PLAYSTATION if self._kind == PLAYSTATION else XBOX

    def name(self, button: str) -> str:
        return display_name(button, self.style())

    def available(self) -> bool:
        return sys.platform == "win32"

    # -- using it -------------------------------------------------------------------------------------------------

    def register(self, hotkey: str, callback: Callable[[], None]) -> bool:
        buttons = buttons_of(hotkey)
        if not buttons or not self.available():
            return False
        with self._lock:
            self._hotkeys[hotkey] = (buttons, callback)
        self._start()
        return True

    def unregister(self, hotkey: str) -> None:
        with self._lock:
            self._hotkeys.pop(hotkey, None)
            self._last_fired.pop(hotkey, None)

    def watch(self, on_change: Callable[[frozenset[str]], None]) -> Callable[[], None]:
        """Reports the buttons held (as "pad south" and so on) whenever they change. Returns a function that stops."""
        with self._lock:
            self._watchers.append(on_change)
        self._start()
        return lambda: self._unwatch(on_change)

    def _unwatch(self, on_change: Callable[[frozenset[str]], None]) -> None:
        with self._lock:
            if on_change in self._watchers:
                self._watchers.remove(on_change)

    def capture(self, on_event: Callable[[frozenset[str], frozenset[str]], None] | None) -> None:
        """While set, every change is also given to on_event(held, released), for picking a new hotkey."""
        self._capture = on_event
        if on_event is not None:
            self._start()

    # -- the polling ----------------------------------------------------------------------------------------------

    def _start(self) -> None:
        if self._thread is not None or not self.available():
            return
        self._thread = threading.Thread(target=self._run, name="gamepad", daemon=True)
        self._thread.start()

    def _run(self) -> None:
        self._xinput = _load_xinput()
        try:
            self._winmm = ctypes.WinDLL("winmm")
        except OSError:
            self._winmm = None
        next_look = [0.0] * 4
        while True:
            try:
                held, kind = self._read(next_look)
                self._handle(held, kind)
            except Exception:  # noqa: BLE001 - a controller that misbehaves must not stop the others
                logging.getLogger(__name__).debug("Reading the controllers failed", exc_info=True)
            time.sleep(_POLL_SECONDS)

    def _read(self, next_look: list[float]) -> tuple[frozenset[str], str]:
        """Every button held on every controller now, and the kind of the one that has something held."""
        held: set[str] = set()
        kind = ""
        now = time.monotonic()
        if self._xinput is not None:
            for slot in range(4):
                if now < next_look[slot]:
                    continue
                state = _XInputState()
                if self._xinput.XInputGetState(slot, ctypes.byref(state)) != 0:
                    next_look[slot] = now + _LOOK_SECONDS
                    continue
                pad = state.gamepad
                pressed = {name for bit, name in _XINPUT_BUTTONS.items() if pad.buttons & bit}
                if pad.left_trigger >= _TRIGGER_THRESHOLD:
                    pressed.add("lt")
                if pad.right_trigger >= _TRIGGER_THRESHOLD:
                    pressed.add("rt")
                if pressed:
                    held |= pressed
                    kind = XBOX
        if self._winmm is not None:
            found, other_kind = self._read_joysticks()
            if found:
                held |= found
                kind = other_kind
        if kind:
            self._kind = kind
        return frozenset(held), kind

    def _read_joysticks(self) -> tuple[set[str], str]:
        """The older joystick interface: PlayStation and other controllers. Xbox ones are left to XInput."""
        now = time.monotonic()
        if now >= self._joy_next_scan:
            # Which devices are there is asked every few seconds, not every poll.
            self._joy_next_scan = now + _LOOK_SECONDS
            self._joy_devices = self._scan_joysticks()
        held: set[str] = set()
        kind = ""
        for device, sony in self._joy_devices:
            info = _JoyInfo()
            info.size = ctypes.sizeof(info)
            info.flags = 0xFF  # Everything: buttons and the hat.
            if self._winmm.joyGetPosEx(device, ctypes.byref(info)) != 0:
                continue
            mapping = _SONY_BUTTONS if sony else _GENERIC_BUTTONS
            pressed = {name for bit, name in mapping.items() if info.buttons & (1 << bit)}
            pressed |= _pov_buttons(info.pov)
            if pressed:
                held |= pressed
                kind = PLAYSTATION if sony else GENERIC
        return held, kind

    def _scan_joysticks(self) -> list[tuple[int, bool]]:
        """The (device number, whether it is a PlayStation controller) of the joysticks plugged in."""
        found = []
        for device in range(self._winmm.joyGetNumDevs()):
            info = _JoyInfo()
            info.size = ctypes.sizeof(info)
            info.flags = 0xFF
            if self._winmm.joyGetPosEx(device, ctypes.byref(info)) != 0:
                continue
            caps = _JoyCaps()
            if self._winmm.joyGetDevCapsW(device, ctypes.byref(caps), ctypes.sizeof(caps)) != 0:
                continue
            if caps.mid == _MICROSOFT:
                continue  # An Xbox controller: XInput reads it.
            found.append((device, caps.mid == _SONY))
        return found

    def feed(self, held: frozenset[str], kind: str = "") -> None:
        """Takes the buttons held now (what polling reads; also lets a test press buttons)."""
        self._handle(held, kind)

    def _handle(self, held: frozenset[str], kind: str) -> None:
        previous = self._held
        if held == previous:
            return
        self._held = held
        if kind and kind != self._kind:
            logging.info("Controller in use: %s", kind)
        if kind:
            self._kind = kind
        pressed, released = held - previous, previous - held
        with self._lock:
            watchers = list(self._watchers)
            hotkeys = list(self._hotkeys.items())
        capture = self._capture
        for watcher in watchers:
            watcher(frozenset(PREFIX + name for name in held))
        if capture is not None:
            capture(held, frozenset(released))
            return
        if self.suspended or not pressed:
            return
        now = time.monotonic()
        # A combo fires when its last button goes down with the rest already held. When a longer combo fits what is
        # held, the shorter ones inside it (A, inside LB+A) stay quiet.
        matches = [item for item in hotkeys if pressed & item[1][0] and item[1][0] <= held]
        longest = max((len(buttons) for _, (buttons, _) in matches), default=0)
        for hotkey, (buttons, callback) in matches:
            if len(buttons) < longest:
                continue
            last = self._last_fired.get(hotkey)
            if last is not None and now - last < _DEBOUNCE_SECONDS:
                continue
            self._last_fired[hotkey] = now
            callback()


# One for the whole program: the hotkey service uses it, and so does what draws the buttons.
service = GamepadService()

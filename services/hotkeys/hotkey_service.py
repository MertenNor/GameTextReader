"""Global hotkey registration and capture. No Qt/UI code here: callers hand
this service a hotkey string and a plain callback, and get told when
something fires - the UI side just wires buttons/rows to that callback.

Callbacks run on the keyboard/mouse library's background hook thread, not the
Qt main thread. Callers that need to touch widgets must bridge back via a Qt
signal themselves.
"""
import ctypes
import logging
import sys
import time
from typing import Callable, Optional

import keyboard
import mouse

from services.hotkeys import gamepad_service

MODIFIER_KEYS = {"ctrl", "alt", "shift", "windows"}

# Holding a hotkey down generates a stream of repeated key-down events from the
# OS's own key-repeat, which would otherwise re-fire the callback many times a
# second for as long as it's held. 300 ms is long enough to swallow the repeats.
TRIGGER_DEBOUNCE_SECONDS = 0.3

MODIFIER_ALIASES = {
    "left ctrl": "ctrl", "right ctrl": "ctrl",
    "left alt": "alt", "right alt": "alt", "alt gr": "alt",
    "left shift": "shift", "right shift": "shift",
    "left windows": "windows", "right windows": "windows",
    # A keyboard set to another language can name its modifier keys in that language: they are still Ctrl, Shift and Alt.
    "skift": "shift", "venstre skift": "shift", "høyre skift": "shift", "kontroll": "ctrl", "venstre kontroll": "ctrl",
    "høyre kontroll": "ctrl", "kontrol": "ctrl", "umschalt": "shift", "strg": "ctrl",
}

# Keys that exist twice, in the main row and on the numpad, and have one name for both.
KEYPAD_SHARED_KEYS = frozenset({"0", "1", "2", "3", "4", "5", "6", "7", "8", "9", "enter"})

NUMPAD_SCAN_CODES = {
    82: "num 0", 79: "num 1", 80: "num 2", 81: "num 3", 75: "num 4",
    76: "num 5", 77: "num 6", 71: "num 7", 72: "num 8", 73: "num 9",
    78: "num +", 74: "num -", 55: "num *", 53: "num /",
    83: "num .", 28: "num enter",
}


def _normalize_key_name(name: str) -> str:
    return MODIFIER_ALIASES.get(name, name)


def _combo_string(held: set[str]) -> str:
    modifiers = [m for m in ("ctrl", "alt", "shift", "windows") if m in held]
    non_modifiers = sorted(k for k in held if k not in MODIFIER_KEYS)
    return "+".join(modifiers + non_modifiers)


def _drop_released(held: dict) -> None:
    """Forgets held keys the system says are up: a release the hook never got (while another program had the
    keyboard, say) would otherwise leave the key looking held."""
    if sys.platform != "win32":
        return
    try:
        user32 = ctypes.windll.user32
        for key in list(held):
            if not isinstance(key, int) or not 0 < key < 0x100:
                continue
            virtual_key = user32.MapVirtualKeyW(key, 3)  # MAPVK_VSC_TO_VK_EX
            if virtual_key and not user32.GetAsyncKeyState(virtual_key) & 0x8000:
                del held[key]
    except Exception:  # noqa: BLE001 - only a safety net
        pass


def _resolve_key_name(event: object) -> str:
    scan_code = getattr(event, "scan_code", None)
    if getattr(event, "is_keypad", False) and scan_code in NUMPAD_SCAN_CODES:
        return NUMPAD_SCAN_CODES[scan_code]
    return _normalize_key_name(getattr(event, "name", None) or "")


# Several hotkeys for the same thing are written in one string, with this between them: "a | space".
SEPARATOR = " | "


def alternatives(hotkey: str | None) -> list[str]:
    """The hotkeys in a string that can hold several ("a | space" is ["a", "space"])."""
    return [part for part in (hotkey or "").split(SEPARATOR) if part]


def join_alternatives(hotkeys: list[str]) -> str | None:
    """The hotkeys written as one string; None when there are none."""
    return SEPARATOR.join(hotkeys) if hotkeys else None


def without(hotkey: str | None, taken: str) -> str | None:
    """The hotkeys left when one of them is taken away."""
    return join_alternatives([part for part in alternatives(hotkey) if part != taken])


class HotkeyService:
    """Registers global keyboard/mouse hotkeys and lets the UI capture a new one."""

    def __init__(self) -> None:
        self._callbacks: dict[str, Callable[[], None]] = {}
        # The strings with several hotkeys that were registered, and which of their hotkeys took.
        self._composites: dict[str, list[str]] = {}
        # Who has each hotkey: what it is for (for telling the user) and what to do when it is taken away.
        self._owners: dict[str, tuple[Callable[[], str] | None, Callable[[str], None] | None]] = {}
        self._keyboard_hooks: dict[str, object] = {}
        self._mouse_hook: object | None = None
        self._capturing = False
        self._last_triggered: dict[str, float] = {}
        self._suspended = False
        # A hotkey that keeps working while the others are suspended (the one that closes the Area Editor).
        self._kept: str | None = None
        # Whether capture_next() accepts a left/right mouse click as a
        # hotkey. Off by default: those buttons are used for everything else.
        self.allow_mouse_left_right = False
        # Set while a settings window is open (if the user wants that), so
        # typing in it can't trigger a read. Separate from suspend_all(),
        # which the area pickers turn on and off on their own.
        self.paused_for_window = False
        # The master hotkey (it turns every other hotkey on and off), and whether the others are off now.
        self.master_hotkey: str | None = None
        self.master_off = False
        # Whether the last key that went down was on the numpad (see _register_one: a main-row 2 and Numpad 2 are both "2" to the keyboard
        # library, and a hotkey set to one must not answer to the other).
        self._last_down_was_keypad = False
        self._keypad_watch: object | None = None

    def suspend_all(self, keep: str | None = None) -> None:
        """Stop registered hotkeys from firing, e.g. while an area-selection
        overlay has the screen (so a game's own hotkeys held while dragging
        don't also trigger a read mid-drag). keep: one hotkey that goes on working."""
        self._suspended = True
        self._kept = keep

    def resume_all(self) -> None:
        self._suspended = False
        self._kept = None

    def is_suspended(self) -> bool:
        return self._suspended

    def register(
        self,
        hotkey: str,
        callback: Callable[[], None],
        name: Callable[[], str] | None = None,
        on_taken: Callable[[str], None] | None = None,
    ) -> bool:
        """hotkey can be several, written as one string (see alternatives): each one starts the same thing.
        name: what the hotkey is for ("Stop Reading"). on_taken: called with the hotkey when the user gives it to
        something else (see take_away); the owner then lets go of it and shows that it has one less. True when at
        least one of the hotkeys is registered."""
        parts = alternatives(hotkey)
        if len(parts) <= 1:
            return self._register_one(hotkey, callback, name, on_taken)
        done = [part for part in parts if self._register_one(part, callback, name, on_taken)]
        if done:
            self._composites[hotkey] = done
        return bool(done)

    def _register_one(
        self,
        hotkey: str,
        callback: Callable[[], None],
        name: Callable[[], str] | None,
        on_taken: Callable[[str], None] | None,
    ) -> bool:
        if not hotkey or self.is_registered(hotkey):
            return False

        debounced_callback = self._debounced(hotkey, callback, name)

        try:
            if gamepad_service.is_pad_hotkey(hotkey):
                if not gamepad_service.service.register(hotkey, debounced_callback):
                    return False
            elif hotkey.startswith("mouse "):
                self._register_mouse(hotkey)
            elif hotkey.startswith("num "):
                self._keyboard_hooks[hotkey] = keyboard.hook(self._make_numpad_handler(hotkey))
            else:
                last_key = hotkey.rsplit("+", 1)[-1]
                if last_key in KEYPAD_SHARED_KEYS:
                    self._watch_keypad()
                    plain = debounced_callback
                    # A hotkey set to the main-row 2 does not answer to Numpad 2 (Numpad 2 has its own: "num 2").
                    debounced_callback = lambda plain=plain: None if self._last_down_was_keypad else plain()  # noqa: E731
                self._keyboard_hooks[hotkey] = keyboard.add_hotkey(hotkey, debounced_callback)
        except Exception as error:
            logging.warning("Hotkey %s couldn't be registered: %s", hotkey, error)
            return False

        self._callbacks[hotkey] = debounced_callback
        self._owners[hotkey] = (name, on_taken)
        logging.debug("Hotkey %s registered", hotkey)
        return True

    def _watch_keypad(self) -> None:
        """Starts noting whether each key that goes down is a numpad key. Started before the first hotkey that needs it is registered, so
        it sees a key press before that hotkey does."""
        if self._keypad_watch is None:
            def note(event: object) -> None:
                if getattr(event, "event_type", None) == keyboard.KEY_DOWN:
                    self._last_down_was_keypad = bool(getattr(event, "is_keypad", False))

            self._keypad_watch = keyboard.hook(note)

    def _debounced(
        self, hotkey: str, callback: Callable[[], None], name: Callable[[], str] | None = None
    ) -> Callable[[], None]:
        def wrapped() -> None:
            if (self._suspended and hotkey not in alternatives(self._kept)) or self.paused_for_window or (self.master_off and hotkey not in alternatives(self.master_hotkey)):
                logging.debug("Hotkey %s pressed, but hotkeys are paused", hotkey)
                return
            now = time.monotonic()
            last = self._last_triggered.get(hotkey)
            if last is not None and now - last < TRIGGER_DEBOUNCE_SECONDS:
                return
            self._last_triggered[hotkey] = now
            logging.info("Hotkey %s pressed%s", hotkey, f" ({name()})" if name is not None else "")
            callback()

        return wrapped

    def unregister(self, hotkey: str) -> None:
        """Lets go of a hotkey, or of all the hotkeys of a string with several."""
        done = self._composites.pop(hotkey, None)
        if done is not None:
            for part in done:
                self._unregister_one(part)
            return
        self._unregister_one(hotkey)

    def _unregister_one(self, hotkey: str) -> None:
        if gamepad_service.is_pad_hotkey(hotkey):
            gamepad_service.service.unregister(hotkey)
        hook = self._keyboard_hooks.pop(hotkey, None)
        if hook is not None:
            try:
                if hotkey.startswith("num "):
                    keyboard.unhook(hook)
                else:
                    keyboard.remove_hotkey(hook)
            except Exception as error:
                logging.warning("Hotkey %s couldn't be unregistered: %s", hotkey, error)

        self._callbacks.pop(hotkey, None)
        self._owners.pop(hotkey, None)
        self._last_triggered.pop(hotkey, None)
        logging.debug("Hotkey %s unregistered", hotkey)

        if hotkey.startswith("mouse ") and not any(h.startswith("mouse ") for h in self._callbacks):
            if self._mouse_hook is not None:
                mouse.unhook(self._mouse_hook)
                self._mouse_hook = None

    def unregister_all(self) -> None:
        self._composites.clear()
        for hotkey in list(self._callbacks):
            self._unregister_one(hotkey)

    def is_registered(self, hotkey: str) -> bool:
        return hotkey in self._callbacks

    def uses_key(self, key: str) -> bool:
        """Whether a hotkey (alone or in a combo with others) ends in this key, like "num 1"."""
        return any(hotkey.rsplit("+", 1)[-1] == key for hotkey in self._callbacks)

    def owner_name(self, hotkey: str) -> str | None:
        """What a registered hotkey is for, or None when that isn't known."""
        name = self._owners.get(hotkey, (None, None))[0]
        return name() if name is not None else None

    def take_away(self, hotkey: str) -> None:
        """Frees a hotkey so something else can have it: its owner is told, and lets go of it."""
        on_taken = self._owners.get(hotkey, (None, None))[1]
        if on_taken is not None:
            on_taken(hotkey)
        if self.is_registered(hotkey):
            self.unregister(hotkey)

    def _make_numpad_handler(self, hotkey: str) -> Callable[[object], None]:
        def handler(event: object) -> None:
            if (
                getattr(event, "event_type", None) == keyboard.KEY_DOWN
                # A main-row key can share a scan code with a numpad key (Numpad / and the "-" of Norwegian layouts).
                and getattr(event, "is_keypad", False)
                and NUMPAD_SCAN_CODES.get(getattr(event, "scan_code", None)) == hotkey
            ):
                self._callbacks[hotkey]()

        return handler

    def _register_mouse(self, hotkey: str) -> None:
        if self._mouse_hook is None:
            self._mouse_hook = mouse.hook(self._on_mouse_event)

    def _on_mouse_event(self, event: object) -> None:
        if isinstance(event, mouse.ButtonEvent) and event.event_type == mouse.DOWN:
            callback = self._callbacks.get(f"mouse {event.button}")
            if callback is not None:
                callback()

    def capture_next(
        self,
        on_captured: Callable[[Optional[str]], None],
        allow_mouse: bool = True,
        on_progress: Optional[Callable[[str], None]] = None,
    ) -> Callable[[], None]:
        """Listen for a chord of keys and report it as a hotkey string once released.

        Keys build up in a held set as they're pressed, so multiple keys can be
        held at once (e.g. ctrl+shift+f1); the combo finalizes on the first
        release, using everything that was held up to that point. A single
        mouse click still finalizes immediately, since it's not a chord. allow_mouse is about the left and right
        buttons only; the middle and side buttons (3, 4, 5) are always accepted.
        on_progress, if given, is called with the combo string built so far
        after every key press, so a caller can show it live while it's held.
        Calls on_captured(hotkey), or on_captured(None) if cancelled (Escape,
        or a capture already running). Returns a function that cancels early.
        """
        if self._capturing:
            on_captured(None)
            return lambda: None

        self._capturing = True
        done = False
        held: set[str] = set()
        # A controller's buttons pressed while picking: the combo is what was held until the first one is let go.
        pad_combo: set[str] = set()

        def on_pad(pad_held: frozenset[str], released: frozenset[str]) -> None:
            if pad_held:
                pad_combo.update(pad_held)
                if on_progress is not None:
                    on_progress(gamepad_service.combo_string(pad_combo))
            if released and pad_combo:
                finish(gamepad_service.combo_string(pad_combo))

        def finish(hotkey: Optional[str]) -> None:
            nonlocal done
            if done:
                return
            done = True
            self._capturing = False
            gamepad_service.service.capture(None)
            keyboard.unhook(kb_hook)
            if mouse_hook is not None:
                mouse.unhook(mouse_hook)
            on_captured(hotkey)

        def on_key_event(event: object) -> None:
            event_type = getattr(event, "event_type", None)

            if event_type == keyboard.KEY_DOWN:
                name = _resolve_key_name(event)
                if name == "esc":
                    finish(None)
                    return

                held.add(name)

                if on_progress is not None:
                    on_progress(_combo_string(held))

            elif event_type == keyboard.KEY_UP:
                non_modifiers = [k for k in held if k not in MODIFIER_KEYS]
                if not non_modifiers:
                    held.clear()
                    if on_progress is not None:
                        on_progress("")
                    return
                finish(_combo_string(held))

        def on_mouse_event(event: object) -> None:
            if isinstance(event, mouse.ButtonEvent) and event.event_type == mouse.DOWN:
                # The middle button and the side buttons (3, 4, 5) always count; left and right only when allowed
                # (they are needed for clicking everywhere else).
                if event.button in ("left", "right") and not allow_mouse:
                    return
                finish(f"mouse {event.button}")

        kb_hook = keyboard.hook(on_key_event)
        mouse_hook = mouse.hook(on_mouse_event)
        gamepad_service.service.capture(on_pad)

        return lambda: finish(None)

    def watch_keys(self, on_change: Callable[[frozenset[str]], None]) -> Callable[[], None]:
        """Continuously report the set of currently-held keys as it changes.

        Meant for live UI feedback (e.g. highlighting a hotkey while one of
        its keys is being held), not for triggering anything. Returns a
        function that stops watching.
        """
        # By scan code, not by name: a key's name can change between its press and its release (Shift let go
        # first makes "A" an "a"), and a release under another name left the key stuck as held.
        held: dict[object, str] = {}
        pad_held: frozenset[str] = frozenset()

        def handler(event: object) -> None:
            event_type = getattr(event, "event_type", None)
            if event_type not in (keyboard.KEY_DOWN, keyboard.KEY_UP):
                return

            name = _resolve_key_name(event)
            key = getattr(event, "scan_code", None) or name
            if event_type == keyboard.KEY_DOWN:
                held[key] = name
            else:
                held.pop(key, None)
            _drop_released(held)

            on_change(frozenset(held.values()) | pad_held)

        def on_pad_change(buttons: frozenset[str]) -> None:
            nonlocal pad_held
            pad_held = buttons
            on_change(frozenset(held.values()) | pad_held)

        hook = keyboard.hook(handler)
        stop_pad = gamepad_service.service.watch(on_pad_change)

        def stop() -> None:
            keyboard.unhook(hook)
            stop_pad()

        return stop

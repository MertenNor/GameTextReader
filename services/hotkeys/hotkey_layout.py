"""Keys of a hotkey that mean the same on every keyboard: a layout that is shared writes a key by the place it has on the keyboard, so the
key that is "æ" on a Norwegian keyboard is written as the key at the same place on a US keyboard ("'"), and is "æ" again for the person
who opens it on a Norwegian keyboard (and "'" for one with a US keyboard). Letters and digits keep their names where the keyboards agree.

No Qt/UI code here. In a hotkey itself only keys that are one character are changed: modifiers (Ctrl, Shift...), F keys, the keypad and the rest
are stored the same everywhere. What is shown for them follows the keyboard's language (see shown_name). Looking up what a place on the keyboard is called on this computer is only done on Windows; elsewhere nothing is changed.

A layout file saved here keeps this keyboard's names in its hotkeys, and says beside them (under BLOCK):
- "keyboard": the keyboard those names are from, and "places": the place of each (by its US name), for another keyboard to find the same keys"""
import re
import sys
from collections.abc import Callable

# What the key at each place (scan code) is called on a US keyboard, for the keys that carry a character.
US_NAMES = {
    2: "1", 3: "2", 4: "3", 5: "4", 6: "5", 7: "6", 8: "7", 9: "8", 10: "9", 11: "0", 12: "-", 13: "=",
    16: "q", 17: "w", 18: "e", 19: "r", 20: "t", 21: "y", 22: "u", 23: "i", 24: "o", 25: "p", 26: "[", 27: "]",
    30: "a", 31: "s", 32: "d", 33: "f", 34: "g", 35: "h", 36: "j", 37: "k", 38: "l", 39: ";", 40: "'", 41: "`", 43: "\\",
    44: "z", 45: "x", 46: "c", 47: "v", 48: "b", 49: "n", 50: "m", 51: ",", 52: ".", 53: "/",
    # The extra key left of Z that most keyboards outside the US have (a US keyboard has none). "<" is only a stand-in name for its place.
    86: "<",
}
_SCAN_OF_US = {name: scan for scan, name in US_NAMES.items()}
MARK = "shared"  # What a layout says in "hotkey_names" when its keys are written this way.


def local_name_of(scan: int) -> str | None:
    """What the key at this place on the keyboard of this computer is called (one character), or None when it can't be told."""
    if sys.platform != "win32":
        return None
    try:
        import ctypes

        user32 = ctypes.windll.user32
        virtual = user32.MapVirtualKeyW(scan, 1)  # MAPVK_VSC_TO_VK
        char = user32.MapVirtualKeyW(virtual, 2) if virtual else 0  # MAPVK_VK_TO_CHAR
        return chr(char & 0x7FFF).lower() if char else None
    except (OSError, AttributeError, ValueError):
        return None


def _scan_of_local(name: str, local_name: Callable[[int], str | None]) -> int | None:
    """The place on the keyboard of this computer that has the key called `name`, among the places a US keyboard has a character on."""
    for scan in US_NAMES:
        if local_name(scan) == name:
            return scan
    return None


def _convert_part(part: str, mapper: Callable[[str], str]) -> str:
    return mapper(part) if len(part) == 1 else part


def _convert(hotkey: str, mapper: Callable[[str], str]) -> str:
    """Every key of a hotkey ("ctrl+a | f5" holds two) through `mapper`; the keys that are not one character are left as they are."""
    result = []
    for one in hotkey.split(" | "):
        if one.startswith("mouse "):
            result.append(one)
            continue
        protected = re.sub(r"num \+", "num PLUS", one)
        parts = [_convert_part(part.replace("num PLUS", "num +"), mapper) for part in protected.split("+")]
        result.append("+".join(parts))
    return " | ".join(result)


def to_shared(hotkey: str, local_name: Callable[[int], str | None] = local_name_of) -> str:
    """A hotkey as it is written in a layout that is shared: each one-character key by its name on a US keyboard."""
    def mapper(name: str) -> str:
        scan = _scan_of_local(name, local_name)
        return US_NAMES.get(scan, name) if scan is not None else name

    return _convert(hotkey, mapper)


def from_shared(hotkey: str, local_name: Callable[[int], str | None] = local_name_of) -> str:
    """A hotkey of a shared layout as the keys are called on this computer's keyboard (a key it has no name for is left as it is)."""
    def mapper(name: str) -> str:
        scan = _SCAN_OF_US.get(name)
        local = local_name(scan) if scan is not None else None
        return local if local and len(local) == 1 else name

    return _convert(hotkey, mapper)


BLOCK = "keys"  # Where a layout file says the above.

# (scan code, extended) of the keys that are not a character and have a name in the keyboard's language.
_NAMED_KEYS = {
    "esc": (1, 0), "backspace": (14, 0), "tab": (15, 0), "enter": (28, 0), "ctrl": (29, 0), "shift": (42, 0), "alt": (56, 0),
    "space": (57, 0), "caps lock": (58, 0), "scroll lock": (70, 0), "pause": (69, 0), "num lock": (69, 1), "home": (71, 1), "up": (72, 1),
    "page up": (73, 1), "left": (75, 1), "right": (77, 1), "end": (79, 1), "down": (80, 1), "page down": (81, 1), "insert": (82, 1),
    "delete": (83, 1), "print screen": (55, 1),
}

_display_keyboard = ""  # The keyboard (as keyboard_id writes it) whose names are shown; "" follows the one Windows is using.


def keyboard_id() -> str:
    """Which keyboard layout is in use, as Windows numbers it; "" where that can't be told."""
    if sys.platform != "win32":
        return ""
    try:
        import ctypes

        return f"{ctypes.windll.user32.GetKeyboardLayout(0) & 0xFFFFFFFF:08x}"
    except (OSError, AttributeError):
        return ""


def installed_keyboards() -> list[tuple[str, str]]:
    """The keyboard layouts Windows has set up, as (keyboard id, the language in words), each language once. Empty elsewhere."""
    if sys.platform != "win32":
        return []
    try:
        import ctypes

        user32 = ctypes.windll.user32
        user32.GetKeyboardLayoutList.argtypes = [ctypes.c_int, ctypes.POINTER(ctypes.c_void_p)]
        count = user32.GetKeyboardLayoutList(0, None)
        handles = (ctypes.c_void_p * count)()
        user32.GetKeyboardLayoutList(count, handles)
        found: dict[str, str] = {}
        for handle in handles:
            value = (handle or 0) & 0xFFFFFFFF
            buffer = ctypes.create_unicode_buffer(120)
            # The high half says which keyboard it is (a Norwegian keyboard used while typing English is still a Norwegian one); the low
            # half, the typing language, is used when the high half is a special variant (F000 and up).
            keyboard_part = value >> 16
            language = keyboard_part if 0 < keyboard_part < 0xF000 else value & 0xFFFF
            ctypes.windll.kernel32.GetLocaleInfoW(language, 0x00000002, buffer, len(buffer))  # LOCALE_SLOCALIZEDDISPLAYNAME
            name = buffer.value or f"{value:08x}"
            found.setdefault(name, f"{value:08x}")
        return [(identifier, name) for name, identifier in found.items()]
    except (OSError, AttributeError, ValueError):
        return []


def set_display_keyboard(identifier: str) -> None:
    """Show the names of this keyboard (an id of installed_keyboards); "" follows the one Windows is using. Only the names change, not
    which keys work."""
    global _display_keyboard
    _display_keyboard = identifier


def _named_on(key: str, identifier: str) -> str | None:
    """What the keyboard with this id calls a key, or None when that can't be told (a character key is looked up by its place)."""
    if sys.platform != "win32":
        return None
    try:
        import ctypes

        user32 = ctypes.windll.user32
        user32.GetKeyboardLayout.restype = ctypes.c_void_p
        user32.ActivateKeyboardLayout.argtypes = [ctypes.c_void_p, ctypes.c_uint]
        user32.ActivateKeyboardLayout.restype = ctypes.c_void_p
        user32.MapVirtualKeyExW.argtypes = [ctypes.c_uint, ctypes.c_uint, ctypes.c_void_p]
        handle = ctypes.c_void_p(int(identifier, 16))
        if len(key) == 1:  # A character: the key at the same place on that keyboard.
            scan = _scan_of_local(key, local_name_of)
            if scan is None:
                return None
            virtual = user32.MapVirtualKeyExW(scan, 1, handle)
            char = user32.MapVirtualKeyExW(virtual, 2, handle) if virtual else 0
            return chr(char & 0x7FFF).upper() if char else None
        previous = user32.ActivateKeyboardLayout(handle, 0)
        try:
            return keyboard_name_of(key, follow=True)
        finally:
            if previous:
                user32.ActivateKeyboardLayout(ctypes.c_void_p(previous), 0)
    except (OSError, AttributeError, ValueError):
        return None


def keyboard_name_of(key: str, follow: bool = False) -> str | None:
    """What this keyboard's language calls a key that is not a character ("shift" is "SKIFT" on a Norwegian one), or None."""
    found = _NAMED_KEYS.get(key)
    if found is None or sys.platform != "win32":
        return None
    try:
        import ctypes

        buffer = ctypes.create_unicode_buffer(64)
        scan, extended = found
        ctypes.windll.user32.GetKeyNameTextW((scan << 16) | (extended << 24), buffer, len(buffer))
        return buffer.value.upper() or None
    except (OSError, AttributeError):
        return None


def shown_name(key: str) -> str | None:
    """What to show for one key of a hotkey, or None to show it as it is stored."""
    if _display_keyboard:
        found = _named_on(key, _display_keyboard)
        if found:
            return found
    return keyboard_name_of(key)


def _keys_in(node) -> set[str]:
    """Every keyboard key used by a hotkey anywhere in a layout."""
    found: set[str] = set()

    def collect(hotkey: str) -> str:
        for one in hotkey.split(" | "):
            if one.startswith("mouse "):
                continue
            for part in one.replace("num +", "num PLUS").split("+"):
                if part and not part.startswith(("num ", "pad ", "pad:")):
                    found.add(part)
        return hotkey

    convert_layout(node, collect)
    return found


def key_block(layout: dict, old: dict | None = None) -> dict | None:
    """What a layout being saved on this computer says about its keys. `old`: what it said before, kept where the keyboard can't be told."""
    mine = keyboard_id()
    if not mine:
        return old
    keys = _keys_in(layout)
    places = {key: to_shared(key) for key in keys if len(key) == 1}
    return {"keyboard": mine, "places": places}


def localize(layout: dict, block: dict | None) -> None:
    """A layout saved on a computer with another keyboard: its keys get the names this keyboard has for the same places."""
    mine = keyboard_id()
    if not mine or not isinstance(block, dict) or block.get("keyboard") in (None, "", mine):
        return
    places = block.get("places") or {}
    convert_layout(layout, lambda hotkey: _convert(hotkey, lambda key: from_shared(places[key]) if key in places else key))


def convert_layout(node, converter: Callable[[str], str]) -> None:
    """Every hotkey in a layout (any value under "hotkey", or a name ending in "_hotkey") through `converter`. Changes what it is given."""
    if isinstance(node, dict):
        for key, value in node.items():
            if isinstance(value, str) and value and (key == "hotkey" or key.endswith("_hotkey")):
                node[key] = converter(value)
            else:
                convert_layout(value, converter)
    elif isinstance(node, list):
        for item in node:
            convert_layout(item, converter)

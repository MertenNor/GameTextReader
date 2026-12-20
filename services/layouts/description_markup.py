"""The little bit of markup a layout's description may use, so it can be written like a short post:
    # Title        a line that starts with "# " is a title
    - Item         a line that starts with "- " is a bullet point
    1. Item        a line that starts with a number and a dot is a numbered point (they are counted again when shown)
    ---            a line of only dashes is a divider line
    **bold**       words between two pairs of stars are bold
    //italic//     words between two pairs of slashes are in italics
    [[ctrl + F1]]  a hotkey, shown as key caps where the description is displayed
No Qt/UI code here: callers hand this service the words a maker typed and get back blocks of pieces (words, or a hotkey in
the form the rest of the app stores hotkeys in), or the same words as plain text for reading aloud and searching. The
description is only ever read by this service and drawn by the app: nothing in it is run, and no web code in it is used.

A description has a limit: MAX_CHARS characters, MAX_LINES lines with words in them, MAX_TOTAL_LINES lines in all, and no more
than MAX_BLANK empty lines in a row, so one can never fill the panel. fit_limits() cuts a text down to that; everything that shows a description does it first, so a file from someone else
is held to it too.

Anything else a maker types stays plain words. A [[ ]] with nothing sensible inside it is left as it was typed.
"""
import re
from dataclasses import dataclass

_TAG = re.compile(r"\[\[([^\[\]]+)\]\]")
_MODIFIERS = ("ctrl", "alt", "shift", "windows")
_ALIASES = {
    "control": "ctrl", "win": "windows", "super": "windows", "cmd": "windows", "return": "enter", "esc": "escape",
    "del": "delete", "ins": "insert", "pgup": "page up", "pgdn": "page down", "pageup": "page up", "pagedown": "page down",
}
# Key names as some other keyboard languages write them, in the English the preview shows. The key caps of a description are
# English whatever the maker's keyboard says, so a layout reads the same for everyone.
_OTHER_LANGUAGES = {
    # Norwegian, Danish, Swedish
    "skift": "shift", "kontroll": "ctrl", "kontrol": "ctrl", "ctrl": "ctrl", "alt gr": "alt", "mellomrom": "space",
    "mellemrum": "space", "mellanslag": "space", "retur": "enter", "returtast": "enter", "slett": "delete", "slet": "delete",
    "radera": "delete", "sett inn": "insert", "indsæt": "insert", "infoga": "insert", "hjem": "home", "slutt": "end",
    "slut": "end", "side opp": "page up", "side ned": "page down", "sida upp": "page up", "sida ned": "page down",
    "tilbake": "backspace", "bakover": "backspace", "tilbaketast": "backspace", "tabulator": "tab", "escape": "escape",
    "pil opp": "up", "pil ned": "down", "pil venstre": "left", "pil høyre": "right", "pil hoyre": "right",
    "opp": "up", "ned": "down", "venstre": "left", "høyre": "right", "hoyre": "right",
    # German
    "umschalt": "shift", "umschalttaste": "shift", "strg": "ctrl", "steuerung": "ctrl", "leertaste": "space",
    "eingabe": "enter", "entf": "delete", "einfg": "insert", "pos1": "home", "ende": "end", "bild auf": "page up",
    "bild ab": "page down", "rücktaste": "backspace", "pfeil oben": "up", "pfeil unten": "down", "pfeil links": "left",
    "pfeil rechts": "right",
}
_SIDES = ("left ", "right ", "venstre ", "høyre ", "hoyre ", "links ", "rechts ")
# How a maker may write a mouse button, and how the app calls it.
_MOUSE = {"left": "left", "1": "left", "right": "right", "2": "right", "middle": "middle", "3": "middle", "wheel": "middle",
          "4": "x", "x": "x", "x1": "x", "5": "x2", "x2": "x2"}
MAX_KEYS = 4  # A hotkey of more keys than this is not a hotkey: it is left as typed.
# Filler lines an earlier description or draft may have started with. They are taken out when it is sent.
HINT_AUTOMATIONS = "Write Description here.."
HINT_RULES = "Write Description here if needed."
MAX_CHARS = 2000  # The most a description can be, with its markup.
MAX_LINES = 25  # The most lines with words in them. Empty lines used for spacing are not counted here.
MAX_TOTAL_LINES = 40  # The most lines of any kind.
MAX_BLANK = 8  # The most empty lines in a row.


@dataclass(frozen=True)
class Piece:
    text: str = ""  # Plain words, when this piece is not a hotkey.
    hotkey: str = ""  # The hotkey in the app's own form ("ctrl+f1", "num 6", "mouse x"), when it is one.
    bold: bool = False  # The words are between ** and **.
    italic: bool = False  # The words are between // and //.


@dataclass(frozen=True)
class Block:
    kind: str  # "title", "bullet", "number", "divider" or "text" (a line of words, or an empty one).
    pieces: list


def _key(word: str) -> str:
    word = " ".join(word.lower().split())
    for prefix in ("numpad ", "num ", "keypad "):
        if word.startswith(prefix) and len(word) > len(prefix):
            return "num " + word[len(prefix):].strip()
    # "left shift" and "right skift" are the key they are a side of.
    for side in _SIDES:
        if word.startswith(side) and _name(word[len(side):]) in _MODIFIERS:
            return _name(word[len(side):])
    return _name(word)


def _name(word: str) -> str:
    """One key name in English: an alias, a name from another keyboard language, or the word as it is."""
    return _ALIASES.get(word) or _OTHER_LANGUAGES.get(word, word)


def normalize(inside: str) -> str | None:
    """What was typed between [[ and ]] as a hotkey in the app's form, or None when it is not a hotkey. Keys are joined with
    "+" and may come in any order or case: the modifiers (Ctrl, Alt, Shift, Windows) are put first."""
    text = inside.strip()
    if not text:
        return None
    mouse = re.fullmatch(r"(?:mouse|mouse button|mb)\s*(\w+)", text.lower())
    if mouse:
        button = _MOUSE.get(mouse.group(1))
        return f"mouse {button}" if button else None
    # "num +" has a plus that is a key: protect it while splitting at the plus signs that join keys.
    protected = re.sub(r"(?i)\b(num|numpad|keypad)\s*\+", "num PLUS", text)
    parts = [_key(part.replace("num PLUS", "num +")) for part in protected.split("+")]
    if not parts or any(not part for part in parts) or len(parts) > MAX_KEYS:
        return None
    if any(len(part) > 12 and not part.startswith("num ") for part in parts):
        return None  # A sentence, not a key.
    modifiers = [m for m in _MODIFIERS if m in parts]
    others = [part for part in parts if part not in _MODIFIERS]
    return "+".join(modifiers + others)


def _hotkeys_in(text: str, bold: bool, italic: bool) -> list[Piece]:
    """Words and hotkeys of one stretch of a line, in order."""
    pieces: list[Piece] = []
    position = 0
    for found in _TAG.finditer(text):
        hotkey = normalize(found.group(1))
        if hotkey is None:
            continue
        if found.start() > position:
            pieces.append(Piece(text=text[position:found.start()], bold=bold, italic=italic))
        pieces.append(Piece(hotkey=hotkey, bold=bold, italic=italic))
        position = found.end()
    if position < len(text):
        pieces.append(Piece(text=text[position:], bold=bold, italic=italic))
    return pieces


_STYLE_MARKS = re.compile(r"(\*\*|//)")


def _inline(line: str) -> list[Piece]:
    """One line as words (some bold or in italics) and hotkeys. A ** or // with no pair is left as typed."""
    tokens = _STYLE_MARKS.split(line)
    # A mark counts only when it has another of its kind to close it: pair them in order, and the odd one out stays as text.
    seen = {"**": [], "//": []}
    for number, token in enumerate(tokens):
        if token in seen:
            seen[token].append(number)
    literal = {positions[-1] for positions in seen.values() if len(positions) % 2}
    bold = italic = False
    pieces: list[Piece] = []
    for number, token in enumerate(tokens):
        if token in seen and number not in literal:
            if token == "**":
                bold = not bold
            else:
                italic = not italic
        elif token:
            pieces += _hotkeys_in(token, bold, italic)
    return pieces


_NUMBERED = re.compile(r"^\d{1,3}\. ")
_DIVIDER = re.compile(r"^-{3,}$")


def without_unfilled(text: str) -> str:
    """The description as it is sent: the lines to write over that were left as they were are taken out, and so is a title that has nothing
    under it (also one that was only left with nothing when those lines went). What was written stays as it is."""
    lines = [line for line in (text or "").replace("\r\n", "\n").split("\n") if line.strip() not in (HINT_AUTOMATIONS, HINT_RULES)]
    while True:
        kept = []
        for number, line in enumerate(lines):
            if line.strip().startswith("# "):
                under = []
                for later in lines[number + 1:]:
                    if later.strip().startswith("# "):
                        break
                    under.append(later)
                if not any(item.strip() and not _DIVIDER.match(item.strip()) for item in under):
                    continue
            kept.append(line)
        if len(kept) == len(lines):
            break
        lines = kept
    return "\n".join(lines).strip("\n")


def has_empty_title(text: str) -> bool:
    """Whether a title (a line that starts with "# ") has nothing under it before the next title or the end (a divider is not something)."""
    lines = (text or "").replace("\r\n", "\n").split("\n")
    for number, line in enumerate(lines):
        if not line.strip().startswith("# "):
            continue
        under = []
        for later in lines[number + 1:]:
            if later.strip().startswith("# "):
                break
            under.append(later)
        if not any(item.strip() and not _DIVIDER.match(item.strip()) for item in under):
            return True
    return False


def english_hotkey(hotkey: str) -> str:
    """A hotkey as the app stores hotkeys, with the key names in English: a keyboard in another language names Shift "skift", so
    "skift+f1" is "shift+f1". Several hotkeys in one string (a | b) are each done. A part that can't be read is left as it was."""
    parts = []
    for one in (hotkey or "").split(" | "):
        parts.append(normalize(one) or one)
    return " | ".join(parts)


def fit_limits(text: str) -> str:
    """The description cut down to the limits: no more than MAX_BLANK empty lines in a row, MAX_LINES lines with words, MAX_TOTAL_LINES
    lines in all and MAX_CHARS characters. Words that are within the limits come back as they were."""
    lines = (text or "").replace("\r\n", "\n").replace("\r", "\n").split("\n")
    kept: list[str] = []
    blanks = 0
    with_words = 0
    for line in lines:
        if not line.strip():
            blanks += 1
            if blanks > MAX_BLANK:
                continue
            kept.append("")
        else:
            blanks = 0
            if with_words >= MAX_LINES:
                break
            with_words += 1
            kept.append(line)
        if len(kept) >= MAX_TOTAL_LINES:
            break
    return "\n".join(kept)[:MAX_CHARS]


def blocks(text: str) -> list[Block]:
    """The description as lines: a title, a bullet point, a numbered point, a divider, or words (an empty line is a gap)."""
    found: list[Block] = []
    for line in fit_limits(text).split("\n"):
        stripped = line.strip()
        if _DIVIDER.match(stripped):
            found.append(Block("divider", []))
        elif stripped.startswith("# "):
            found.append(Block("title", _inline(stripped[2:].strip())))
        elif stripped[:2] == "- " or stripped.startswith("\u2022 "):
            found.append(Block("bullet", _inline(stripped[2:].strip())))
        elif _NUMBERED.match(stripped):
            found.append(Block("number", _inline(_NUMBERED.sub("", stripped, count=1).strip())))
        else:
            found.append(Block("text", _inline(line.rstrip())))
    return found


def parse(text: str) -> list[Piece]:
    """The description as words and hotkeys, in order (every line one after the other)."""
    return [piece for block in blocks(text) for piece in block.pieces]


def spoken(hotkey: str) -> str:
    """A hotkey in words: "ctrl+f1" is "Ctrl + F1", "num 6" is "Numpad 6", "mouse x" is "Mouse 4"."""
    if hotkey.startswith("mouse "):
        button = hotkey.removeprefix("mouse ")
        return {"left": "Left Mouse Button", "right": "Right Mouse Button", "middle": "Mouse 3 (Middle)", "x": "Mouse 4", "x2": "Mouse 5"}.get(button, f"Mouse {button}")
    words = []
    for part in re.sub(r"(?i)num \+", "num PLUS", hotkey).split("+"):
        part = part.replace("num PLUS", "num +")
        words.append(f"Numpad {part[4:].upper()}" if part.startswith("num ") else part.title() if len(part) > 2 else part.upper())
    return " + ".join(words)


def tag_text(hotkey: str) -> str:
    """A hotkey (as the app stores it) written the way it goes between [[ and ]], so that it reads back as the same hotkey:
    "ctrl+f1" is "Ctrl + F1", "num 6" is "Numpad 6", "mouse x" is "Mouse 4"."""
    if hotkey.startswith("mouse "):
        button = hotkey.removeprefix("mouse ")
        return "Mouse " + {"left": "Left", "right": "Right", "middle": "Middle", "x": "4", "x2": "5"}.get(button, button)
    return spoken(hotkey)


def plain(text: str) -> str:
    """The description as plain words, a line for each: each [[hotkey]] written out ("Ctrl + F1"), no #, ** or //, a bullet point
    as "\u2022 words" and a numbered one as "1. words". For reading aloud and searching."""
    lines = []
    count = 0
    for block in blocks(text):
        count = count + 1 if block.kind == "number" else 0
        words = "".join(piece.text or spoken(piece.hotkey) for piece in block.pieces)
        if block.kind == "bullet":
            lines.append(f"\u2022 {words}")
        elif block.kind == "number":
            lines.append(f"{count}. {words}")
        elif block.kind != "divider":
            lines.append(words)
    return "\n".join(lines)


def one_line(text: str) -> str:
    """The same words on one line (for the card's few lines of the description)."""
    return " ".join(plain(text).replace("\u2022", "").split())


# -- helpers for the buttons of the box the description is written in --------------------------------------


def toggle_line_prefix(text: str, start: int, end: int, prefix: str) -> tuple[str, int, int]:
    """Puts `prefix` ("# " or "- ") at the start of every line the selection touches, or takes it off when they all have it
    already. A line with another kind of prefix ("# ", "- " or a number) gets this one instead. Returns the new text and where the touched
    lines are."""
    first = text.rfind("\n", 0, start) + 1
    last = text.find("\n", max(end, start))
    last = len(text) if last < 0 else last
    lines = text[first:last].split("\n")
    numbered = prefix == "1. "

    def has(line: str) -> bool:
        return bool(_NUMBERED.match(line)) if numbered else line.startswith(prefix)

    def without(line: str) -> str:
        return _NUMBERED.sub("", line, count=1) if numbered else line[len(prefix):]

    def counts(line: str) -> bool:
        return bool(line.strip()) and not _DIVIDER.match(line.strip())  # A blank line or a divider is left as it is.

    removing = all(has(line) for line in lines if counts(line)) and any(counts(line) for line in lines)
    changed = []
    for line in lines:
        if not counts(line):
            changed.append(line)
            continue
        if removing:
            changed.append(without(line) if has(line) else line)
            continue
        for other in ("# ", "- "):
            if other != prefix and line.startswith(other):
                line = line[len(other):]
        if not numbered and _NUMBERED.match(line):
            line = _NUMBERED.sub("", line, count=1)
        changed.append(line if has(line) or not line.strip() else prefix + line)
    block = "\n".join(changed)
    return text[:first] + block + text[last:], first, first + len(block)


def toggle_wrap(text: str, start: int, end: int, marker: str = "**") -> tuple[str, int, int]:
    """Puts `marker` before and after the selected words, or takes it off when they have it. With nothing selected, a pair is
    put at the cursor and the cursor goes between them. Returns the new text and the selection."""
    size = len(marker)
    if start == end:
        return text[:start] + marker * 2 + text[end:], start + size, start + size
    chosen = text[start:end]
    if chosen.startswith(marker) and chosen.endswith(marker) and len(chosen) >= 2 * size:
        return text[:start] + chosen[size:-size] + text[end:], start, end - 2 * size
    if text[max(start - size, 0):start] == marker and text[end:end + size] == marker:
        return text[:start - size] + chosen + text[end + size:], start - size, end - size
    return text[:start] + marker + chosen + marker + text[end:], start + size, end + size


def insert_divider(text: str, position: int) -> tuple[str, int, int]:
    """Puts a divider line (---) on a line of its own after the line the cursor is on. Returns the new text and the cursor."""
    end = text.find("\n", position)
    end = len(text) if end < 0 else end
    new = text[:end] + "\n---\n" + text[end + 1:] if end < len(text) else text + "\n---\n"
    where = end + 5
    return new, where, where

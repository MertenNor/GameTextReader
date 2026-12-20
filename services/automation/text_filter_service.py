"""Text Filters: clean up recognized text before it's read aloud - ignored
words, OCR mix-ups, usernames, gibberish, units, text already read. No
Qt/UI code here: callers hand this service text (and which area it came
from) and get the filtered text back.

Each layout has its own filter settings, saved inside the layout file.
"""
import re
from dataclasses import asdict, dataclass, fields

LETTERS = "letters"
LETTERS_AND_NUMBERS = "letters_and_numbers"
LETTERS_AND_LONE_NUMBERS = "letters_and_lone_numbers"

# How many already-read lines "Ignore text already read" remembers per area.
MAX_REMEMBERED_LINES = 1000


@dataclass
class TextFilterSettings:
    # Words or phrases never read, separated by commas (or new lines).
    ignored_words: str = ""
    # Fix common OCR mix-ups, like "|" for "I" or "H3LLO" for "HELLO".
    char_normalization: bool = True
    # Remove everything but letters (and, depending on letters_keep, numbers).
    letters_only: bool = False
    letters_keep: str = LETTERS
    # Skip a chat name at the start of a line, like "Player123: ".
    ignore_usernames: bool = False
    # Skip lines this area already read before.
    ignore_already_read: bool = False
    # Skip words that look like garbage, like "xxxx" or "qwrtzp".
    ignore_gibberish: bool = False
    # Read units after a number in full, like "5 kg" as "5 Kilograms".
    unit_detection: bool = False

    def to_dict(self) -> dict:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict | None) -> "TextFilterSettings":
        known = {f.name for f in fields(cls)}
        return cls(**{key: value for key, value in (data or {}).items() if key in known})

    @classmethod
    def from_previous_version_layout(cls, data: dict) -> "TextFilterSettings":
        """The same options from a previous version's layout file."""
        letters_keep = LETTERS
        if data.get("letters_only_numbers"):
            letters_keep = LETTERS_AND_NUMBERS
        elif data.get("standalone_numbers"):
            letters_keep = LETTERS_AND_LONE_NUMBERS
        return cls(
            ignored_words=str(data.get("bad_word_list") or ""),
            char_normalization=bool(data.get("char_normalization", True)),
            letters_only=bool(data.get("letters_only", False)),
            letters_keep=letters_keep,
            ignore_usernames=bool(data.get("ignore_usernames", False)),
            ignore_already_read=bool(data.get("ignore_previous", False)),
            ignore_gibberish=bool(data.get("ignore_gibberish", False)),
            unit_detection=bool(data.get("better_unit_detection", False)),
        )


@dataclass
class FilteredText:
    text: str
    # True when there was text, but every line of it had been read before:
    # the read should stay silent rather than say "No text found".
    only_already_read: bool = False


class TextFilters:
    """The current layout's filter settings, plus what "Ignore text
    already read" remembers (in memory only, per area)."""

    def __init__(self) -> None:
        self.settings = TextFilterSettings()
        self._already_read: dict[object, list[str]] = {}

    def load(self, settings: TextFilterSettings) -> None:
        self.settings = settings
        self._already_read.clear()

    def apply(self, text: str, area: object = None) -> FilteredText:
        """area: which area this scan is from, so text already read is
        remembered separately for each area."""
        return apply_filters(text, self.settings, self._already_read, area)


def apply_filters(
    text: str,
    settings: TextFilterSettings,
    already_read: dict | None = None,
    area: object = None,
) -> FilteredText:
    """Every enabled filter, in a fixed order. Without already_read, "Ignore
    text already read" is skipped (e.g. for a preview)."""
    lines = [line for line in text.splitlines() if line.strip()]

    if settings.ignore_usernames:
        lines = [_USERNAME.sub("", line) for line in lines]
    ignored = _ignored_items(settings.ignored_words)
    if ignored:
        lines = [_remove_ignored(line, ignored) for line in lines]
    if settings.ignore_gibberish:
        lines = [_remove_gibberish(line) for line in lines]
    if settings.char_normalization:
        lines = [_normalize(line) for line in lines]
    if settings.letters_only:
        lines = [_letters_only(line, settings.letters_keep) for line in lines]
    if settings.unit_detection:
        lines = [_UNIT.sub(_spell_unit, line) for line in lines]

    lines = [" ".join(line.split()) for line in lines]
    lines = [line for line in lines if line]

    if settings.ignore_already_read and already_read is not None and lines:
        seen = already_read.setdefault(area, [])
        fresh = [line for line in lines if line not in seen]
        for line in fresh:
            seen.append(line)
        del seen[:-MAX_REMEMBERED_LINES]
        if not fresh:
            return FilteredText("", only_already_read=True)
        lines = fresh

    return FilteredText("\n".join(lines))


# -- the individual filters ----------------------------------------------------

# A chat name at the start of a line: one name-like word, then ":" or ";".
_USERNAME = re.compile(r"^\s*[\w.\-\[\]]{2,24}\s*[:;]\s*")


def _ignored_items(raw: str) -> list[str]:
    return [item.strip() for item in re.split(r"[,\n]", raw) if item.strip()]


def _remove_ignored(line: str, ignored: list[str]) -> str:
    """Whole words or phrases only, any case: "Tip" doesn't touch "Tipped".
    Punctuation right after a removed word goes too ("Tip:" leaves no ":")."""
    for item in sorted(ignored, key=len, reverse=True):
        line = re.sub(r"(?<!\w)" + re.escape(item) + r"(?!\w)[:;,]?", " ", line, flags=re.IGNORECASE)
    return line


# Common OCR mix-ups: digits and symbols misread in place of letters,
# as (uppercase, lowercase) so the fix matches the letters around it.
_LETTER_FIXES = {
    "0": ("O", "o"), "1": ("I", "l"), "2": ("Z", "z"), "3": ("E", "e"), "4": ("A", "a"),
    "5": ("S", "s"), "7": ("T", "t"), "8": ("B", "b"), "§": ("S", "s"), "€": ("E", "e"),
}
# A mix-up character with a letter right before and right after it.
_MIXED_UP = re.compile(r"(?<=[^\W\d_])[" + "".join(_LETTER_FIXES) + r"](?=[^\W\d_])")


def _normalize(line: str) -> str:
    # "|" is almost always a misread "I", and speech engines skip it, so it
    # is fixed everywhere.
    line = line.replace("|", "I")
    # Only between two letters ("H3LLO", "B0B"), so numbers are never
    # touched, even next to letters ("50", "x3", "Lv5", "MP3", "Win10").
    def fix(match: re.Match) -> str:
        before = line[match.start() - 1]
        upper, lower = _LETTER_FIXES[match.group()]
        return upper if before.isupper() else lower
    return _MIXED_UP.sub(fix, line)


def _letters_only(line: str, keep: str) -> str:
    words = []
    for word in line.split():
        if keep == LETTERS_AND_LONE_NUMBERS and re.fullmatch(r"\d[\d.,]*", word.strip(".,!?;:")):
            words.append(word.strip(".,!?;:"))
            continue
        allowed = (lambda c: c.isalnum()) if keep == LETTERS_AND_NUMBERS else (lambda c: c.isalpha())
        kept = "".join(c for c in word if allowed(c))
        if kept:
            words.append(kept)
    return " ".join(words)


# Single symbols that mean something on their own and are kept.
_MEANINGFUL_SYMBOLS = set("&+%$€£¥#@=?!|-/:")
# Thin characters OCR invents from borders, bars and textures, often mixed
# up with each other ("Il1|", "l1.").
# Apostrophes aren't included: "I'll" is a real word.
_THIN = set("Il1|!i.,:;`\"-_~=^°¦")
# Vowels in Latin-script languages, accented ones included. The vowel
# checks below only run on words written entirely in these letters, since
# other scripts (Cyrillic, Greek, Chinese...) have their own.
_LATIN_VOWELS = set("aeiouyàáâãäåæèéêëìíîïòóôõöøœùúûüýÿąęįųėīūōēāőű")
_LATIN_LETTER = re.compile(r"[a-zà-ɏ]")


def _is_gibberish(word: str) -> bool:
    """Whether one word looks like OCR garbage rather than text."""
    if not any(c.isalnum() for c in word):
        # Only symbols, like "~-;" or "=_". A lone meaningful one stays.
        return not (len(word) == 1 and word in _MEANINGFUL_SYMBOLS)
    mixed = any(c.isalpha() for c in word) and not word.isalpha()
    if len(word) >= 3 and mixed and all(c in _THIN for c in word):
        return True  # Thin letters mixed with thin marks or digits, like "Il1|"
    symbols = sum(not c.isalnum() for c in word.strip(".,!?;:'\"()"))
    if symbols > sum(c.isalnum() for c in word):
        return True  # Mostly symbols, like "a~#;"

    letters = "".join(c for c in word.lower() if c.isalpha())
    if len(letters) < 4:
        return False
    if any(c.isdigit() for c in word) and len(word) <= 4:
        return False  # like "2x", "3D", "v2"
    if max(letters.count(c) for c in set(letters)) / len(letters) > 0.6:
        return True  # "aaaa", "xxxx"
    if len(letters) >= 8 and letters == letters[:2] * (len(letters) // 2):
        return True  # "abababab" ("haha" and "hahaha" are fine)
    if all(_LATIN_LETTER.match(c) for c in letters):
        if not _LATIN_VOWELS & set(letters):
            return True  # no vowels at all
        if re.search(r"[^" + "".join(_LATIN_VOWELS) + r"]{6,}", letters):
            return True  # six consonants in a row ("strengths" has five)
    return False


def _is_solid(word: str) -> bool:
    """A word that clearly is text: two or more letters, or a number."""
    return sum(c.isalpha() for c in word) >= 2 or any(c.isdigit() for c in word)


def _remove_gibberish(line: str) -> str:
    words = line.split()
    kept = [word for word in words if not _is_gibberish(word)]
    # A line that's mostly garbage (texture noise read as "I l ~ . i") is
    # dropped whole, rather than reading out the few stray letters left.
    if len(words) >= 3 and sum(_is_solid(word) for word in kept) < 0.4 * len(words):
        return ""
    return " ".join(kept)


_UNITS = {
    "kg": "Kilograms", "g": "Grams", "lb": "Pounds", "ib": "Pounds", "lbs": "Pounds",
    "km": "Kilometers", "m": "Meters", "cm": "Centimeters", "mm": "Millimeters",
    "mi": "Miles", "ft": "Feet", "in": "Inches",
    "l": "Liters", "ml": "Milliliters", "gal": "Gallons",
    "c": "Celsius", "f": "Fahrenheit",
    "kr": "Crowns", "eur": "Euros", "usd": "US Dollars", "sek": "Swedish Crowns",
    "nok": "Norwegian Crowns", "dkk": "Danish Crowns", "£": "Pounds Sterling",
}
# A number followed by a unit, e.g. "5 kg", "5kg", "20°C" is left to the
# speech engine (it reads "°" itself).
_UNIT = re.compile(
    r"(?<![\w.])(\d+(?:[.,]\d+)?)(\s*)(" + "|".join(sorted(map(re.escape, _UNITS), key=len, reverse=True)) + r")(?!\w)",
    re.IGNORECASE,
)


def _spell_unit(match: re.Match) -> str:
    return f"{match.group(1)} {_UNITS[match.group(3).lower()]}"

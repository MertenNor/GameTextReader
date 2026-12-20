"""Looks for bad words in what a person typed (a layout's name, its description and so on) before it is sent in to be shared. No
Qt/UI code here: callers hand it text and get the bad words found in it back.

It catches the usual tricks: capital letters, numbers and signs for letters ("sh1t", "f@ck"), letters stretched out ("fuuuck"),
letters spread out ("f u c k", "f.u.c.k"), and a bad word with something added ("shitty", "bitches"). It doesn't match a
bad word that is only a part of an ordinary word where that would be wrong ("class", "cockpit", "Scunthorpe").

The words are kept scrambled (ROT13) so reading this file doesn't show them. The list is a start, and can be added to.
"""
import codecs
import re
import unicodedata

# Found anywhere in a word (these don't turn up inside ordinary words, apart from the few in ALLOWED).
_STRONG = (
    "shpx fuvg phag ovgpu onfgneq juber fyhg avttre avttn snttbg ergneq jnaxre gjng cvff cbea qvyqb wvmm phzfubg oybjwbo "
    "unaqwbo nffubyr qvpxurnq qbhpur genaal zbgureshpxre ohyyfuvg"
)
# Found only as a whole word, or with a common ending (they are parts of ordinary words, like "class" and "cockpit").
_EXACT = "nff nefr qvpx pbpx chffl gvgf snt xvxr fcvp tbbx pbba phz"
STRONG = tuple(codecs.decode(_STRONG, "rot13").split())
EXACT = tuple(codecs.decode(_EXACT, "rot13").split())
# Ordinary words that contain a bad word.
ALLOWED = frozenset({
    "scunthorpe", "shiitake", "shitake", "pissarro", "retardant", "retardants", "cumulative", "cucumber", "document", "assassin",
    "assess", "assist", "assume", "class", "pass", "mass", "grass", "glass", "brass", "bass", "cassette", "passage", "compass",
})
_ENDINGS = ("", "s", "es", "ed", "ing", "er", "ers", "y", "ies")
_LOOKALIKES = str.maketrans({"0": "o", "1": "i", "3": "e", "4": "a", "5": "s", "7": "t", "8": "b", "@": "a", "$": "s", "!": "i", "+": "t"})
MOST = 12  # How many bad words are reported.


def _plain(text: str) -> str:
    """Lower case, without accents."""
    return "".join(c for c in unicodedata.normalize("NFKD", text.lower()) if not unicodedata.combining(c))


def _letters(word: str) -> str:
    """The word with signs and numbers read as the letters they stand for, and only letters left."""
    return re.sub(r"[^a-z]", "", _plain(word).translate(_LOOKALIKES))


def _once(word: str) -> str:
    """A letter said again and again written once: "fuuuck" is "fuck"."""
    return re.sub(r"(.)\1+", r"\1", word)


_STRONG_ONCE = tuple(_once(word) for word in STRONG)


def _is_bad(word: str) -> bool:
    if not word or word in ALLOWED:
        return False
    stretched = _once(word)
    if any(bad in word for bad in STRONG) or any(bad in stretched for bad in _STRONG_ONCE):
        return not any(allowed in word for allowed in ALLOWED if len(allowed) > 5)
    return any(word == bad + ending for bad in EXACT for ending in _ENDINGS)


_MASK = "*#@$%&!?"


def _is_masked(token: str) -> bool:
    """A bad word with letters hidden behind signs ("f*ck", "sh!t", "f@ck", "b**ch"). A sign stands for any one letter, and at least
    two real letters must be left, so a bare "a**" is not a word."""
    word = _plain(token).strip(".,;:()[]{}\"'")
    if len(word) < 4 or not any(sign in word for sign in _MASK):
        return False
    real = sum(1 for letter in word if letter not in _MASK)
    if real < 2 or not word[0].isalpha():
        return False
    for bad in (*STRONG, *(w for w in EXACT if len(w) >= 4)):
        if len(bad) == len(word) and all(a in _MASK or a == b for a, b in zip(word, bad)):
            return True
    return False


def find_bad_words(text: str) -> list[str]:
    """The bad words in a text, as they are written there, each said once (the first MOST of them)."""
    found: list[str] = []
    tokens = re.findall(r"\S+", text)  # Words as they are written, with any signs in them ("f@ck", "f.u.c.k").
    for token in tokens:
        if (_is_bad(_letters(token)) or _is_masked(token)) and token not in found:
            found.append(token)
    # Letters spread out: "f u c k", "f.u.c.k". A run of single letters is read as one word.
    run: list[str] = []
    for token in [*tokens, " "]:
        if len(token) == 1 and token.isalnum():
            run.append(token)
            continue
        if len(run) >= 3 and _is_bad(_letters("".join(run))):
            spread = " ".join(run)
            if spread not in found:
                found.append(spread)
        run = []
    return found[:MOST]

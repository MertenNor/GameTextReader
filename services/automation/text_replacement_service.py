"""Text Replacement: rules that rewrite recognized text before it's spoken
(e.g. "lvl" read as "Level"). No Qt/UI code here: callers hand this
service text and get back the rewritten text, plus where the replaced parts
ended up so they can be shown highlighted.

Each layout has its own set of rules, saved inside the layout file.
"""
import logging
import json
import os
import re
from collections.abc import Callable
from dataclasses import asdict, dataclass, field

from constants import PREVIOUS_VERSION_DOCUMENTS_DIR

# Ready-made regex rules, so common cases don't need a hand-written
# pattern - and, picked in the Regex Rule window, a hands-on way to learn
# what a pattern looks like.
PRESETS = [
    {
        "name": 'Skip dice roll results ("DC: 45 Failure")',
        "find": r"\s*DC:\s*\d+\s*(Failure|Success)",
        "replace": "",
        "example": "You open the door. DC: 45 Failure",
    },
    {
        "name": 'Read "x3" as "times 3"',
        "find": r"\bx(\d+)\b",
        "replace": r"times \1",
        "example": "Healing Potion x3",
    },
    {
        "name": 'Read "45/100" as "45 of 100"',
        "find": r"(\d+)\s*/\s*(\d+)",
        "replace": r"\1 of \2",
        "example": "Health 45/100",
    },
    {
        "name": "Skip text in [square brackets]",
        "find": r"\s*\[[^\]]*\]",
        "replace": "",
        "example": "Welcome back [ID 2231] traveler",
    },
    {
        "name": 'Shorten repeated "!!!" or "???" to one',
        "find": r"([!?])\1+",
        "replace": r"\1",
        "example": "What!!! Are you sure???",
    },
    {
        "name": "Remove stray symbols like * # _ ~",
        "find": r"[*#_~|]+",
        "replace": "",
        "example": "*Quest updated* #3",
    },
    {
        "name": 'Skip the speaker\'s name at the start ("Guard: Halt!")',
        "find": r"^[\w ]{1,20}:\s*",
        "replace": "",
        "example": "Guard: Halt! Who goes there?",
    },
]


@dataclass
class ReplacementRule:
    find: str = ""
    replace: str = ""
    match_case: bool = False
    # find is a regular expression, and replace may use \1, \2... for its
    # parenthesized parts. Otherwise find matches as a whole word.
    regex: bool = False
    # A line to try a regex rule on, remembered so its test is ready to go
    # the next time the rule is opened.
    sample: str = ""

    # A Changes rule compares each scan with the area's last one instead
    # of replacing text: CHANGE_NUMBER watches the number after `find`,
    # CHANGE_TEXT the rest of the line after `find` (or, with no `find`, the
    # whole scan). Empty for every other rule.
    change: str = ""
    # What a Changes rule says. In higher_text/lower_text (and same_text),
    # FILL_AMOUNT (or the older "#"), FILL_LAST and FILL_NOW become how much
    # the number changed, its last value and its value now.
    higher_text: str = "[amount] higher than last scan"
    lower_text: str = "[amount] lower than last scan"
    changed_text: str = "Changed:"
    same_text: str = "same as last scan"
    # Say same_text when nothing changed (otherwise nothing extra is said).
    say_same: bool = False
    # Number rules: include how much it changed (the "#"), or leave it out.
    say_amount: bool = True
    # Where the message goes: SAY_BEFORE, SAY_AFTER or SAY_INSTEAD of the
    # number or watched text. Empty: after a number, before text.
    say_position: str = ""
    # Compare with the last scan from any area (the default), instead of
    # only this area's own last scan.
    any_area: bool = True


CHANGE_NUMBER = "number"
CHANGE_TEXT = "text"
# Fill-in words for a Changes rule's wording: how much the number changed,
# what it was on the last scan, and what it is now. "#" is an older way of
# writing FILL_AMOUNT and still works.
FILL_AMOUNT = "[amount]"
FILL_LAST = "[last]"
FILL_NOW = "[now]"
AMOUNT_PLACEHOLDER = "#"

# Where a Changes rule's message is said, relative to what it watches.
SAY_BEFORE = "before"
SAY_AFTER = "after"
SAY_INSTEAD = "instead"


@dataclass
class ReplacedText:
    text: str
    # (start, end) of each replaced part within text, in order.
    spans: list[tuple[int, int]] = field(default_factory=list)


def rule_error(rule: ReplacementRule) -> str | None:
    """Why a rule can't be used, in plain words, or None if it's fine
    (text rules are always fine)."""
    if rule.change == CHANGE_NUMBER and not rule.find.strip():
        return "Type the word in front of the number to watch."
    if rule.change or not rule.regex or not rule.find:
        return None
    try:
        pattern = re.compile(rule.find, 0 if rule.match_case else re.IGNORECASE)
    except re.error as error:
        return f"The pattern isn't valid: {error}"
    try:
        # Python checks the replacement (bad escapes, a \3 the pattern has
        # no part 3 for) up front, even when there's nothing to replace.
        pattern.sub(rule.replace, "")
    except re.error as error:
        return f"The replacement isn't valid: {error}"
    return None


def apply_rules(
    text: str,
    rules: list[ReplacementRule],
    last_scans: dict | None = None,
    area: object = None,
) -> ReplacedText:
    """Regex rules first (in list order), then whole-word rules, longest
    first so "lvl up" wins over "lvl", then Changes rules on the result.
    Rules that are blank or invalid are skipped.

    last_scans: what Changes rules remember between scans (updated here),
    kept separately for each area. Without it, Changes rules do nothing."""
    result = ReplacedText(text)

    for rule in rules:
        if rule.regex and not rule.change and rule.find and rule_error(rule) is None:
            pattern = re.compile(rule.find, 0 if rule.match_case else re.IGNORECASE)
            result = _apply_pass(result, pattern, lambda match, r=rule: match.expand(r.replace))

    plain = [rule for rule in rules if not rule.regex and not rule.change and rule.find.strip()]
    for match_case in (True, False):
        group = {(rule.find if match_case else rule.find.lower()): rule.replace for rule in plain if rule.match_case == match_case}
        if not group:
            continue
        keys = sorted(group, key=len, reverse=True)
        # A whole word: not glued to letters on either side. A number
        # glued on the left ("5lvl") still counts, and gets a space added.
        pattern = re.compile(
            r"(?:(?<!\w)|(?<=\d))(" + "|".join(map(re.escape, keys)) + r")(?!\w)",
            0 if match_case else re.IGNORECASE,
        )

        def replace_word(match: re.Match, group=group, match_case=match_case) -> str:
            found = match.group(1)
            replacement = group[found if match_case else found.lower()]
            glued_to_number = match.start() > 0 and match.string[match.start() - 1].isdigit()
            return (" " + replacement) if glued_to_number else replacement

        result = _apply_pass(result, pattern, replace_word)

    if last_scans is not None:
        # Changes rules all compare the scan as it was before any of them
        # added words, so one's "2 higher" never looks like a change to
        # another.
        scan_text = result.text
        for rule in rules:
            if rule.change and rule_error(rule) is None:
                key = (None if rule.any_area else area, id(rule))
                result = apply_change_rule(result, rule, last_scans, key, scan_text)
    return result


def apply_change_rule(
    current: ReplacedText,
    rule: ReplacementRule,
    last_scans: dict,
    key: object,
    scan_text: str | None = None,
) -> ReplacedText:
    """One Changes rule on one scan: compare with what last_scans[key] holds
    from the previous scan, then remember this scan for the next one.
    scan_text: the scan to compare, if current already has words added."""
    scan_text = current.text if scan_text is None else scan_text
    if rule.change == CHANGE_NUMBER:
        match = _number_after(rule).search(current.text)
        if match is None:
            return current  # Not in this scan: keep comparing with the last one seen.
        value = _to_number(match.group(1))
        previous = last_scans.get(key)
        last_scans[key] = value
        if previous is None:
            return current
        difference = value - previous
        if difference > 0:
            phrase = rule.higher_text
        elif difference < 0:
            phrase = rule.lower_text
        elif rule.say_same:
            phrase = rule.same_text
        else:
            return current
        amount = _format_number(abs(difference)) if rule.say_amount else ""
        for fill_in, filled in (
            (FILL_AMOUNT, amount),
            (AMOUNT_PLACEHOLDER, amount),
            (FILL_LAST, _format_number(previous)),
            (FILL_NOW, _format_number(value)),
        ):
            phrase = phrase.replace(fill_in, filled)
        phrase = " ".join(phrase.split())
        if not phrase:
            return current
        position = rule.say_position or SAY_AFTER
        if position == SAY_BEFORE:
            return _insert(current, match.start(), "", phrase, ". ")
        if position == SAY_INSTEAD:
            return _replace_part(current, match.start(1), match.end(1), phrase)
        return _insert(current, match.end(), ", ", phrase)

    # The text: the whole scan, or only what follows the rule's word on its
    # line (so other changing text in the same area doesn't count).
    if rule.find.strip():
        watched = _text_after(rule).search(scan_text)
        if watched is None:
            return current  # Not in this scan: keep comparing with the last one seen.
        value = watched.group(1).strip()
        located = _text_after(rule).search(current.text)
    else:
        value, located = scan_text, None

    previous = last_scans.get(key)
    last_scans[key] = value
    if previous is None:
        return current
    if value != previous:
        phrase = rule.changed_text.strip()
        if not phrase:
            return current
        position = rule.say_position or SAY_BEFORE
        if position == SAY_AFTER:
            end = located.end(1) if located is not None else len(current.text)
            return _insert(current, end, ", ", phrase)
        if position == SAY_INSTEAD:
            if located is None:
                return ReplacedText(phrase, [(0, len(phrase))])
            return _replace_part(current, located.start(1), located.end(1), phrase)
        start = located.start() if located is not None else 0
        return _insert(current, start, "", phrase, " ")
    if rule.say_same and rule.same_text.strip():
        same = rule.same_text.strip()
        if located is None:
            # Unchanged: say just that, instead of reading it all again.
            return ReplacedText(same, [(0, len(same))])
        return _replace_part(current, located.start(1), located.end(1), same)
    return current


def _text_after(rule: ReplacementRule) -> re.Pattern:
    """The rest of the line after the rule's word, e.g. "Find the key" in
    "Objective: Find the key"."""
    return re.compile(re.escape(rule.find.strip()) + r"[ \t]*(.*)", 0 if rule.match_case else re.IGNORECASE)


def _replace_part(current: ReplacedText, start: int, end: int, replacement: str) -> ReplacedText:
    """current with text[start:end] swapped for replacement, highlighted."""
    shift = len(replacement) - (end - start)
    spans = [(a if a < start else a + shift, b if b <= start else b + shift) for a, b in current.spans if b <= start or a >= end]
    spans.append((start, start + len(replacement)))
    return ReplacedText(current.text[:start] + replacement + current.text[end:], _merge(spans))


def _number_after(rule: ReplacementRule) -> re.Pattern:
    """The first number after the rule's word, e.g. 5 in "Stars: 5"."""
    return re.compile(
        re.escape(rule.find.strip()) + r"\s*(-?\d[\d,]*(?:\.\d+)?)",
        0 if rule.match_case else re.IGNORECASE,
    )


def _to_number(text: str) -> float:
    return float(text.replace(",", ""))  # "1,500" is fifteen hundred


def _format_number(value: float) -> str:
    return str(int(value)) if value == int(value) else f"{value:g}"


def _insert(current: ReplacedText, position: int, before: str, phrase: str, after: str = "") -> ReplacedText:
    """current with before + phrase + after inserted at position. Only the
    phrase itself counts as a replaced (highlighted) part."""
    inserted = before + phrase + after
    shift = len(inserted)
    spans = [
        (start + shift if start >= position else start, end + shift if end > position else end)
        for start, end in current.spans
    ]
    phrase_start = position + len(before)
    spans.append((phrase_start, phrase_start + len(phrase)))
    text = current.text[:position] + inserted + current.text[position:]
    return ReplacedText(text, _merge(spans))


def _apply_pass(current: ReplacedText, pattern: re.Pattern, make_replacement: Callable[[re.Match], str]) -> ReplacedText:
    """One re.sub-style pass that also carries earlier replaced spans along
    to their new positions, merging any the new replacements overlap."""
    text = current.text
    pieces: list[str] = []
    # (old_start, old_end, new_start, new_end) for each replacement made.
    moves: list[tuple[int, int, int, int]] = []
    position = 0
    length = 0
    for match in pattern.finditer(text):
        if match.start() == match.end():
            continue  # an empty match would "replace" nothing
        before = text[position:match.start()]
        replacement = make_replacement(match)
        pieces.append(before)
        length += len(before)
        moves.append((match.start(), match.end(), length, length + len(replacement)))
        pieces.append(replacement)
        length += len(replacement)
        position = match.end()
    if not moves:
        return current
    pieces.append(text[position:])

    def moved(index: int, is_end: bool) -> int:
        shift = 0
        for old_start, old_end, new_start, new_end in moves:
            if old_start < index < old_end or (is_end and index == old_end) or (not is_end and index == old_start):
                return new_end if is_end else new_start
            if old_end <= index:
                shift = new_end - old_end
        return index + shift

    spans = [(moved(start, False), moved(end, True)) for start, end in current.spans]
    spans += [(new_start, new_end) for _, _, new_start, new_end in moves if new_end > new_start]
    return ReplacedText("".join(pieces), _merge(spans))


def _merge(spans: list[tuple[int, int]]) -> list[tuple[int, int]]:
    merged: list[tuple[int, int]] = []
    for start, end in sorted(spans):
        if merged and start <= merged[-1][1]:
            merged[-1] = (merged[-1][0], max(merged[-1][1], end))
        else:
            merged.append((start, end))
    return merged


class TextReplacements:
    """The current layout's rules. Kept in memory and saved as part of the
    layout (see to_dict/load_dict), so each layout - each game - has its
    own set. The switch (enabled) turns every rule off at once; the rules stay."""

    def __init__(self) -> None:
        self.rules: list[ReplacementRule] = []
        self.enabled = True
        # What Changes rules remember from each area's last scan. Only in
        # memory: it starts fresh whenever the app or a layout loads.
        self._last_scans: dict = {}

    def apply(self, text: str, area: object = None) -> ReplacedText:
        """area: which area this scan is from, so each area's Changes rules
        compare with that area's own last scan."""
        if not self.enabled:
            return ReplacedText(text)
        return apply_rules(text, self.rules, self._last_scans, area)

    def to_dict(self) -> dict:
        return {"rules": [asdict(rule) for rule in self.rules], "enabled": self.enabled}

    def load_dict(self, data: dict | None) -> None:
        """Replace everything with a layout's saved rules. No rules saved
        yet (data or its "rules" None, as in older layout files): start from
        the previous version's rules, if it has any."""
        self._last_scans.clear()
        self.enabled = bool((data or {}).get("enabled", True))
        items = (data or {}).get("rules")
        if items is None:
            self.rules = import_previous_version_rules()
            return
        known = ReplacementRule.__dataclass_fields__
        self.rules = [
            ReplacementRule(**{key: value for key, value in item.items() if key in known})
            for item in items
            if isinstance(item, dict)
        ]


def import_previous_version_rules(folder: str = PREVIOUS_VERSION_DOCUMENTS_DIR) -> list[ReplacementRule]:
    """The previous version kept its rules in three files: the replacements
    themselves (JSON with // comments allowed) and two side files marking
    which ones were case-sensitive or regex. Missing or broken files just
    mean no rules."""
    replacements = _read_commented_json(os.path.join(folder, "gamer_units.json"))
    case_sensitive = _read_commented_json(os.path.join(folder, "gamer_units_case_sensitive.json"))
    regex = _read_commented_json(os.path.join(folder, "gamer_units_regex.json"))
    return [
        ReplacementRule(str(find), str(replace), bool(case_sensitive.get(find)), bool(regex.get(find)))
        for find, replace in replacements.items()
    ]


def _read_commented_json(path: str) -> dict:
    try:
        with open(path, encoding="utf-8") as handle:
            content = handle.read()
    except OSError:
        logging.getLogger(__name__).debug("Ignored an error (text_replacement_service.py line 428)", exc_info=True)
        return {}
    content = re.sub(r"(?m)^\s*//.*$", "", content)
    content = re.sub(r"/\*.*?\*/", "", content, flags=re.DOTALL)
    try:
        data = json.loads(content)
    except ValueError:
        logging.getLogger(__name__).debug("Ignored an error (text_replacement_service.py line 434)", exc_info=True)
        return {}
    return data if isinstance(data, dict) else {}


# -- rules from an AI chat ------------------------------------------------

# Pasted by the user into any AI chat; they then describe what they want
# there, and paste the AI's answer back for parse_ai_rules().
AI_PROMPT = r"""I use GameTextReader, a screen reader app that reads text from games aloud.
It has "Text Replacement" rules that change the recognized text before it is spoken.
Please help me write rules. I may not be technical, so keep your questions and
explanations simple and friendly.

Keep every reply short: two or three sentences at most, and ask only one question
at a time. No long explanations, lists of options or background information
unless I ask for them. The only exceptions are examples I ask for and the final
code block.

Never use the word "JSON" or other technical terms when talking to me. Call the
code block "the code you need to paste", for example: "Is that right? Then I'll
create the code you need to paste."

Follow these steps in order:
1. Start with only this short message, nothing else: "Write what rules you would
   like to add. I can also show you a few examples, or you can ask me whether a
   rule is possible."
   Show examples only if I ask for them, two or three at a time, never all at once.
   Show each as a small table with the columns Detected Text, Will Be Read As, Case
   Sensitive and Rule Type, with a one-line explanation in italics right under it.
   You can make up your own examples that fit what I've told you about my game, or
   use these:
   - One table with all three text rules:
       Dmg | Damage | No | Text
       Exp | Experience | No | Text
       Inv | Inventory | No | Text
     "Text rules swap one word for another. Whenever Dmg, Exp or Inv shows up,
     it's read as Damage, Experience or Inventory instead."
   - \bLv\.?\s*(\d+) | Level \1 | No | Pattern
     "Text like "Lv.12", "Lv 12" or "Lv12" is read as "Level 12"."
   - (\d+)\s*-\s*(\d+) | \1 to \2 | No | Pattern
     "Text like "Damage 10-20" is read as "Damage 10 to 20"."
   - \s*\([^)]*\) | (empty) | No | Pattern
     "Anything inside (round brackets) is skipped, for example "(Press E to open)"."
   - (\w)-\s+(\w) | \1\2 | No | Pattern
     "Words split over two lines, like "explo- sion", are joined back into
     "explosion"."
   - Number after: Gold | [amount] higher than last scan / [amount] lower than last scan | No | Changes
     "When the number after Gold goes from 50 to 80, it's read as "Gold 80, 30
     higher than last scan"."
   - Text after: Objective: | New objective: | No | Changes
     "When the objective is different from last time, "New objective:" is said
     before it."
   Only ask me for an example of the text from the game if you really can't
   understand what I mean without one. Never ask for an example just to be safe.
2. Then explain back to me, in plain words, what you understood I want each rule to
   do. Ask me if that is right. If I say yes (or anything like it), go straight to
   step 3. If not, ask what to change, and check again.
3. Only after I confirm, give me the rules as one JSON code block in the format
   below. Right after it, tell me: "Copy the code block above and paste it into
   box 2 in GameTextReader's Add Rule With Help From AI window, then press Add These
   Rules."

At any point I may ask questions or just talk through whether something can be
done. Answer honestly and briefly. Rules can only change or remove text before it
is read aloud, or say what changed since the last scan: they can't change the
voice, the speed, when something is read, or anything else. If what I want can't be done with a rule, say so plainly instead of
making a rule that only partly works.

How rules work:
- A text rule (Rule Type "Text") replaces one exact word or phrase with other text. It only matches
  whole words ("lvl" does not match inside "lvlup"), but a number glued in front
  still matches ("5lvl" becomes "5 Level"). Not case sensitive unless
  "case_sensitive" is true.
- A pattern rule (Rule Type "Pattern"; "regex": true) uses a Python regular expression for text that changes, like
  numbers. In "replace", \1, \2 and so on insert the parts in parentheses.
- A changes rule (Rule Type "Changes") compares each scan with the last one and
  says what changed:
  - "changes": "number" watches the number after the word in "watch", and says
    "higher" when it went up or "lower" when it went down. In those, [amount]
    becomes how much it changed, [last] the number last scan and [now] the number
    now; they can be combined, like "up [amount] from [last], now [now]". With
    "say_amount": false the amount is left out.
    When I make a number changes rule, you can offer me these ready-made
    wordings (shown with 3 last scan and 5 now), or make up a better fit:
      "2 higher than last scan": higher "[amount] higher than last scan",
        lower "[amount] lower than last scan"
      "Higher than 3, now 5": higher "higher than [last], now [now]",
        lower "lower than [last], now [now]"
      "Was 3, now 5": higher and lower both "was [last], now [now]"
      "Up 2, now 5": higher "up [amount], now [now]", lower "down [amount], now [now]"
  - "changes": "text" watches the rest of the line after the word in "watch" (or,
    with "watch": "", the whole scan), and says "changed" when it's different.
  - "say_position": "before", "after" or "instead" (of the number or watched
    text). Default: after a number, before text.
  - "say_same": true also says "same" when nothing changed (for the whole scan,
    only "same" is then read instead of everything again).
  - "any_area": true compares with the last scan from any area; false compares
    each area only with its own last scan.
- Pattern rules run first, then text rules (longest first), then changes rules on
  the result. Mixing all three kinds in one set of rules is fine.

The JSON code block must be in exactly this format:
```json
{
  "rules": [
    {"find": "lvl", "replace": "Level", "case_sensitive": false, "regex": false},
    {"find": "(\\d+)\\s*/\\s*(\\d+)", "replace": "\\1 of \\2", "case_sensitive": false, "regex": true, "sample": "Health 45/100"},
    {"changes": "number", "watch": "Gold", "higher": "[amount] higher than last scan", "lower": "[amount] lower than last scan", "say_amount": true, "say_position": "after", "say_same": false, "same": "same as last scan", "any_area": true},
    {"changes": "text", "watch": "Objective:", "changed": "New objective:", "say_position": "before", "say_same": false, "same": "same as last scan", "any_area": true}
  ]
}
```
Changes rules don't use "find", "replace" or "regex".
Remember that backslashes must be doubled inside JSON strings.
For every pattern rule, include a "sample": a short example line it should change.
Use "replace": "" to remove text completely."""


@dataclass
class RuleProblem:
    """Something in an AI's answer that couldn't be used."""

    # What the user is told, in plain words.
    plain: str
    # The exact problem, for the AI to fix (it understands the details).
    for_ai: str


def parse_ai_rules(answer: str) -> tuple[list[ReplacementRule], list[RuleProblem]]:
    """The usable rules found in an AI's answer to AI_PROMPT, plus a
    problem for anything that couldn't be used."""
    data = _json_object_in(answer)
    items = data.get("rules") if isinstance(data, dict) else None
    if not isinstance(items, list):
        return [], [
            RuleProblem(
                "Couldn't find any rules in the pasted text. Make sure you pasted the whole code the AI gave you.",
                "I couldn't find a valid code block with a \"rules\" list in your answer.",
            )
        ]

    rules: list[ReplacementRule] = []
    problems: list[RuleProblem] = []
    for number, item in enumerate(items, start=1):
        if isinstance(item, dict) and item.get("changes") in (CHANGE_NUMBER, CHANGE_TEXT):
            rule = _changes_rule_from_ai(item)
            if rule.change == CHANGE_NUMBER and not rule.find.strip():
                problems.append(
                    RuleProblem(f"Rule {number}: it has no word to watch", f'Rule {number} is a number changes rule with no "watch" word.')
                )
                continue
            rules.append(rule)
            continue
        if not isinstance(item, dict) or not isinstance(item.get("find"), str) or not item["find"]:
            problems.append(RuleProblem(f"Rule {number}: it has no text to find", f'Rule {number} has no "find" text.'))
            continue
        rule = ReplacementRule(
            find=item["find"],
            replace=str(item.get("replace", "")),
            match_case=bool(item.get("case_sensitive", False)),
            regex=bool(item.get("regex", False)),
            sample=str(item.get("sample", "")),
        )
        error = rule_error(rule)
        if error is not None:
            broken = "the replacement is broken" if error.startswith("The replacement") else "the pattern is broken"
            problems.append(RuleProblem(f"Rule {number} ({rule.find}): {broken}", f"Rule {number} ({rule.find}): {error}"))
            continue
        rules.append(rule)
    return rules, problems



def _changes_rule_from_ai(item: dict) -> ReplacementRule:
    """A Changes rule from an AI's answer; anything missing keeps the
    usual default."""
    defaults = ReplacementRule()
    position = item.get("say_position", "")
    return ReplacementRule(
        find=str(item.get("watch", "")),
        change=item["changes"],
        match_case=bool(item.get("case_sensitive", False)),
        higher_text=str(item.get("higher", defaults.higher_text)),
        lower_text=str(item.get("lower", defaults.lower_text)),
        changed_text=str(item.get("changed", defaults.changed_text)),
        same_text=str(item.get("same", defaults.same_text)),
        say_same=bool(item.get("say_same", defaults.say_same)),
        say_amount=bool(item.get("say_amount", defaults.say_amount)),
        say_position=position if position in (SAY_BEFORE, SAY_AFTER, SAY_INSTEAD) else "",
        any_area=bool(item.get("any_area", defaults.any_area)),
    )


def ai_fix_message(problems: list[RuleProblem]) -> str:
    """A message to paste back into the AI chat so it fixes the problems."""
    details = "\n".join(f"- {problem.for_ai}" for problem in problems)
    return (
        "Some of the rules you gave me have errors:\n"
        f"{details}\n"
        "Please fix them and give me the whole code again, in the same format as before."
    )


def _json_object_in(text: str) -> object | None:
    """The JSON object in text: inside a ``` code block if there is one,
    otherwise from the first { to the last }."""
    block = re.search(r"```(?:json)?\s*(.*?)```", text, re.DOTALL)
    candidate = block.group(1) if block else text
    start, end = candidate.find("{"), candidate.rfind("}")
    if start == -1 or end <= start:
        return None
    try:
        return json.loads(candidate[start : end + 1])
    except ValueError:
        logging.getLogger(__name__).debug("Ignored an error (text_replacement_service.py line 648)", exc_info=True)
        return None


def add_new_rules(existing: list[ReplacementRule], new: list[ReplacementRule]) -> tuple[int, list[str]]:
    """Add new rules to the end of existing (in place), never changing any
    rule already there. A new rule finding the same text (and of the same
    kind) as an existing one is skipped rather than added as a duplicate.
    Returns (number added, the texts of the skipped rules)."""
    added = 0
    skipped: list[str] = []
    for rule in new:
        if any(
            (current.regex, current.change, current.find) == (rule.regex, rule.change, rule.find) for current in existing
        ):
            skipped.append(rule.find)
            continue
        existing.append(rule)
        added += 1
    return added, skipped

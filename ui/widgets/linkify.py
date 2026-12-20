"""Turns the web addresses in a plain text into links, for a label that shows text from somewhere
else (Google's error messages have addresses in them). Everything else in the text is kept as it was."""
import html
import re

_ADDRESS = re.compile(r"https?://[^\s<>\"']+")
# What can end a sentence right after an address, and isn't part of it.
_TRAILING = ".,;:!?)]}"


def linkify(text: str) -> str:
    """The text as HTML, with each web address a link and line breaks kept."""
    parts: list[str] = []
    last = 0
    for match in _ADDRESS.finditer(text):
        address = match.group().rstrip(_TRAILING)
        end = match.start() + len(address)
        parts.append(html.escape(text[last : match.start()]))
        parts.append(f'<a href="{html.escape(address, quote=True)}">{html.escape(address)}</a>')
        last = end
    parts.append(html.escape(text[last:]))
    return "".join(parts).replace("\n", "<br>")

"""The most recent scans, kept in memory only (cleared when the app
restarts). No Qt/UI code here: callers add a scan after each read, and read
the list back to show or replay it.
"""
from collections.abc import Callable
from dataclasses import dataclass, field
from datetime import datetime

MAX_ENTRIES = 20


@dataclass
class ScanEntry:
    time: datetime
    area_name: str
    # Empty when the read found no text. Editable afterwards, so a replay
    # speaks the corrected text.
    text: str
    voice: str | None
    speed: int
    # (start, end) of parts Text Replacement changed, within text. Cleared
    # once the text is edited, since the positions no longer line up.
    replaced_spans: list[tuple[int, int]] = field(default_factory=list)
    # When the text was translated: what was read before that, and how ("Japanese to English").
    original_text: str = ""
    translation: str = ""
    # The tab of the Read Areas editor the area is on (empty for an area that isn't on one).
    tab: str = ""

    @property
    def area_label(self) -> str:
        """The area's name, with its tab when it has one."""
        return f"{self.area_name} ({self.tab})" if self.tab else self.area_name


def format_entries(
    entries: list[ScanEntry], include_time: bool = True, include_area: bool = True, include_translation: bool = True
) -> str:
    """Scans as plain text for a file: the time and area (each can be left out), the text, and for a translated
    one what it was before (also optional)."""
    blocks = []
    for entry in entries:
        heading = " ".join(
            part
            for part in (f"[{entry.time:%Y-%m-%d %H:%M:%S}]" if include_time else "", entry.area_label if include_area else "")
            if part
        )
        lines = [heading] if heading else []
        lines.append(entry.text or "(No text was detected)")
        if entry.translation and include_translation:
            lines.append(f"(Translated from {entry.translation}. Original: {entry.original_text})")
        blocks.append("\n".join(lines))
    return "\n\n".join(blocks) + "\n"


class ScanHistory:
    def __init__(self) -> None:
        self._entries: list[ScanEntry] = []
        self._listeners: list[Callable[[], None]] = []

    def add(
        self,
        area_name: str,
        text: str,
        voice: str | None,
        speed: int,
        replaced_spans: list[tuple[int, int]] | None = None,
        original_text: str = "",
        translation: str = "",
        tab: str = "",
    ) -> ScanEntry:
        stripped = text.strip()
        # Stripping leading space shifts every position by that much.
        offset = len(text) - len(text.lstrip())
        spans = [
            (max(0, start - offset), min(len(stripped), end - offset))
            for start, end in (replaced_spans or [])
            if end - offset > 0 and start - offset < len(stripped)
        ]
        entry = ScanEntry(datetime.now(), area_name, stripped, voice, speed, spans, original_text.strip(), translation, tab)
        self._entries.append(entry)
        del self._entries[:-MAX_ENTRIES]
        self._notify()
        return entry

    def entries(self) -> list[ScanEntry]:
        """Newest first."""
        return list(reversed(self._entries))

    def latest(self) -> ScanEntry | None:
        return self._entries[-1] if self._entries else None

    def remove(self, entries: list[ScanEntry]) -> None:
        """Takes these scans out of the history."""
        gone = {id(entry) for entry in entries}
        self._entries = [entry for entry in self._entries if id(entry) not in gone]
        self._notify()

    def clear(self) -> None:
        self._entries.clear()
        self._notify()

    def subscribe(self, callback: Callable[[], None]) -> None:
        """callback runs after every add or clear."""
        self._listeners.append(callback)

    def _notify(self) -> None:
        for callback in self._listeners:
            callback()

"""Which voices the update checks found new, newest first. No Qt/UI code here: the checks of each voice engine hand this the
keys they found, and the Download or Add Voices list asks for them back."""
import json
import os

from constants import VOICE_FILES_DIR

PATH = os.path.join(VOICE_FILES_DIR, "new_voices.json")
# How many voices of one engine are remembered.
MAX_KEPT = 300


def _read() -> dict:
    try:
        with open(PATH, encoding="utf-8") as handle:
            data = json.load(handle)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def record(engine: str, found_keys: list[str]) -> None:
    """Remembers the voices a check found new (given oldest first, as the engine's list has them). They go first, and they
    are the "fresh" ones until a later check finds more. A check that finds nothing changes nothing."""
    if not found_keys:
        return
    data = _read()
    newest_first = list(reversed(found_keys))
    older = [key for key in (data.get(engine) or {}).get("keys", []) if key not in found_keys]
    data[engine] = {"keys": (newest_first + older)[:MAX_KEPT], "fresh": len(newest_first)}
    try:
        os.makedirs(os.path.dirname(PATH), exist_ok=True)
        with open(PATH, "w", encoding="utf-8") as handle:
            json.dump(data, handle)
    except OSError:
        pass  # Only a convenience list: nothing depends on it.


def latest(engine: str) -> list[str]:
    """The voices found new by the checks so far, newest first."""
    return [str(key) for key in (_read().get(engine) or {}).get("keys", [])]


def fresh(engine: str) -> set[str]:
    """The voices the last check that found any had found (the ones the update window listed)."""
    entry = _read().get(engine) or {}
    return {str(key) for key in entry.get("keys", [])[: int(entry.get("fresh", 0))]}

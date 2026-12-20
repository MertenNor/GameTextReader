"""When the rare support reminder may show. No Qt/UI code here: callers say how things stand and get a yes or no.

It is meant to be very rare: only after the program was started many times, at most once every 30 days, never while something is
being read or watched, and never when the person turned it off in Settings."""
from datetime import date

MIN_LAUNCHES = 20
MIN_DAYS_BETWEEN = 30


def due(enabled: bool, launches: int, last_shown: str, today: date, busy: bool) -> bool:
    """Whether the reminder may show now. last_shown: the date it was last shown as "YYYY-MM-DD" ("" never). busy: something is being
    read, spoken or watched, or a window is open."""
    if not enabled or busy or launches < MIN_LAUNCHES:
        return False
    try:
        previous = date.fromisoformat(last_shown) if last_shown else None
    except ValueError:
        previous = None
    return previous is None or (today - previous).days >= MIN_DAYS_BETWEEN

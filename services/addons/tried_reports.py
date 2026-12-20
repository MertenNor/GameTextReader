"""Which online services the user already said how it went with ("Works" or "Doesn't Work" on the service's card), so the card
stops asking. No Qt/UI code here. Kept as a small file next to the other online-service settings."""
import json
import logging
import os

from constants import ONLINE_SERVICES_DIR

_FILE = os.path.join(ONLINE_SERVICES_DIR, "tried_reports.json")


def _load() -> set[str]:
    try:
        with open(_FILE, encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, ValueError):
        return set()
    return {str(name) for name in data} if isinstance(data, list) else set()


def answered(service: str) -> bool:
    """Whether the user already sent a report about this service (service: its id on the Add-ons page)."""
    return service in _load()


def mark_answered(service: str) -> None:
    found = _load() | {service}
    try:
        os.makedirs(os.path.dirname(_FILE), exist_ok=True)
        with open(_FILE, "w", encoding="utf-8") as handle:
            json.dump(sorted(found), handle)
    except OSError:
        logging.getLogger(__name__).warning("Couldn't save which services were reported on", exc_info=True)

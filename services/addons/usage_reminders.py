"""Which online services remind the user to look at their own usage page (each time the app starts). No Qt/UI code
here. This app does not count what it sends: it could only ever see its own part of the use of a key, so the
reminder points to the service's own pages instead. A service reminds unless the user turned that off."""
import json
import logging
import os

from constants import ONLINE_SERVICES_DIR

_FILE = os.path.join(ONLINE_SERVICES_DIR, "usage_reminders.json")


def _load() -> dict[str, bool]:
    try:
        with open(_FILE, encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, ValueError):
        return {}
    return {str(name): bool(value) for name, value in data.items()} if isinstance(data, dict) else {}


def reminds(service: str) -> bool:
    """Whether the app reminds the user to check this service's usage (service: its id on the Add-ons page)."""
    return _load().get(service, True)


def set_reminds(service: str, on: bool) -> None:
    data = _load()
    data[service] = on
    try:
        os.makedirs(os.path.dirname(_FILE), exist_ok=True)
        with open(_FILE, "w", encoding="utf-8") as handle:
            json.dump(data, handle)
    except OSError:
        logging.getLogger(__name__).warning("Couldn't save the usage reminders", exc_info=True)

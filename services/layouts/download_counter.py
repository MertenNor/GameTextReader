"""The download counter for shared layouts: tells a small counting service (its address is in private_config.py) that a layout was downloaded, and
reads back how many times each layout was. No Qt/UI code here.

Nothing is sent when COUNTER_URL (constants) is empty. What is sent is the shared layout's id and a random ID made on this computer
(kept in a file, not tied to a name or an account), so a download counts once per computer."""
import json
import logging
import os
import urllib.request
import uuid

from constants import APP_DOCUMENTS_DIR, COUNTER_URL
from services.system import web

TIMEOUT = 10
_enabled = True  # The Settings switch: off, nothing is sent (set by the program from the settings).


def set_enabled(enabled: bool) -> None:
    """Turns the counters on or off. Off: no count is sent."""
    global _enabled
    _enabled = bool(enabled)
CLIENT_FILE = os.path.join(APP_DOCUMENTS_DIR, "counter_id.txt")


def client_id() -> str:
    """This computer's anonymous random ID (32 hex letters), made the first time it is needed."""
    try:
        with open(CLIENT_FILE, encoding="utf-8") as handle:
            found = handle.read().strip()
        if len(found) == 32 and all(letter in "0123456789abcdef" for letter in found):
            return found
    except OSError:
        pass
    found = uuid.uuid4().hex
    try:
        os.makedirs(os.path.dirname(CLIENT_FILE), exist_ok=True)
        with open(CLIENT_FILE, "w", encoding="utf-8") as handle:
            handle.write(found)
    except OSError:
        logging.getLogger(__name__).debug("Couldn't keep the counter ID", exc_info=True)
    return found


def report_download(layout_id: str, version: int = 1) -> None:
    """Says a layout (this version of it) was downloaded. Each new version counts again, once per computer. Never raises: a count that
    fails is just not counted."""
    if not COUNTER_URL or not _enabled:
        return
    body = json.dumps({"layout": layout_id, "version": version, "client": client_id()}).encode("utf-8")
    request = urllib.request.Request(
        f"{COUNTER_URL}/download", data=body, method="POST", headers={"User-Agent": web.USER_AGENT, "Content-Type": "application/json"}
    )
    try:
        with web.urlopen(request, TIMEOUT):
            pass
    except OSError:
        logging.getLogger(__name__).debug("Couldn't count the download", exc_info=True)


def report_addon_installed(addon_id: str, name: str) -> None:
    """Says an add-on (its id, like "kokoro", and its name) was installed on this computer. Never raises. Counted once per computer, so
    an update or a new install of the same add-on does not add again. A new add-on in the app shows up in the stats by itself."""
    if not COUNTER_URL or not _enabled:
        return
    body = json.dumps({"addon": addon_id, "name": name, "client": client_id()}).encode("utf-8")
    request = urllib.request.Request(
        f"{COUNTER_URL}/addon", data=body, method="POST", headers={"User-Agent": web.USER_AGENT, "Content-Type": "application/json"}
    )
    try:
        with web.urlopen(request, TIMEOUT):
            pass
    except OSError:
        logging.getLogger(__name__).debug("Couldn't count the add-on install", exc_info=True)


def report_app_download(version: str) -> None:
    """Says an update of GameTextReader (this version number) was downloaded inside the app, once the app can update itself. Never
    raises. Downloads from the GitHub page are counted by GitHub itself."""
    if not COUNTER_URL or not _enabled:
        return
    body = json.dumps({"version": version, "client": client_id()}).encode("utf-8")
    request = urllib.request.Request(
        f"{COUNTER_URL}/app-download", data=body, method="POST", headers={"User-Agent": web.USER_AGENT, "Content-Type": "application/json"}
    )
    try:
        with web.urlopen(request, TIMEOUT):
            pass
    except OSError:
        logging.getLogger(__name__).debug("Couldn't count the update download", exc_info=True)


def fetch_version_counts() -> dict[str, dict[int, int]]:
    """How many times each version of each shared layout was downloaded: {layout id: {version: count}}. Empty when there is no counter, it
    can't be reached, or the counter is the older one that does not keep this (then only the total is known)."""
    if not COUNTER_URL:
        return {}
    request = urllib.request.Request(f"{COUNTER_URL}/version-counts", headers={"User-Agent": web.USER_AGENT})
    try:
        # Not web.urlopen: the older counter has no such address (a "not found"), which is an ordinary answer here and not a warning.
        with urllib.request.urlopen(request, timeout=TIMEOUT, context=web.context()) as response:
            data = json.loads(response.read().decode("utf-8"))
    except (OSError, ValueError):
        logging.getLogger(__name__).debug("The counter does not give the downloads of each version", exc_info=True)
        return {}
    found: dict[str, dict[int, int]] = {}
    for key, versions in (data.items() if isinstance(data, dict) else []):
        if isinstance(versions, dict):
            found[str(key)] = {int(number): int(count) for number, count in versions.items() if str(number).isdigit() and isinstance(count, int)}
    return found


def fetch_counts() -> dict[str, int]:
    """How many times each shared layout was downloaded: {layout id: count}. Empty when there is no counter or it can't be reached."""
    if not COUNTER_URL:
        return {}
    request = urllib.request.Request(f"{COUNTER_URL}/counts", headers={"User-Agent": web.USER_AGENT})
    try:
        with web.urlopen(request, TIMEOUT) as response:
            data = json.loads(response.read().decode("utf-8"))
    except (OSError, ValueError):
        return {}
    return {str(key): int(value) for key, value in data.items() if isinstance(value, int)} if isinstance(data, dict) else {}

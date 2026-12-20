"""Sending a bug report, an idea or other feedback: to the developer's feedback form (no account needed, only the developer sees it) or as
an issue on GitHub (public). No Qt/UI code here: callers hand this service the words and get back text, an address or a saved file.

The form is a Google Form; sending to it is a plain web request with one value for each of its questions. Its address and the names of
its questions are in private_config.py (see constants.py); without it there is no form, and only GitHub is offered."""
import os
import re
import time
import urllib.error
import urllib.parse
import urllib.request

from constants import APP_DOCUMENTS_DIR, APP_TITLE, APP_VERSION, FEEDBACK_FORM_FIELDS, FEEDBACK_FORM_URL, ISSUES_URL
from logging_config import LOG_PATH
from services.system import web

FORM_URL = FEEDBACK_FORM_URL
FIELD_HEARD = FEEDBACK_FORM_FIELDS.get("heard", "")  # "How did you hear about GameTextReader?" (not required)
FIELD_KIND = FEEDBACK_FORM_FIELDS.get("kind", "")  # "What do you want to report?" Bug, Feature or Other.
FIELD_CONTACT = FEEDBACK_FORM_FIELDS.get("contact", "")  # "Contact info, email or username"
FIELD_MESSAGE = FEEDBACK_FORM_FIELDS.get("message", "")  # "Describe your issue / idea here"

KIND_BUG, KIND_IDEA, KIND_FEEDBACK = "bug", "idea", "feedback"
_FORM_KINDS = {KIND_BUG: "Bug", KIND_IDEA: "Feature", KIND_FEEDBACK: "Other"}
_TITLE_KINDS = {KIND_BUG: "Bug", KIND_IDEA: "Idea", KIND_FEEDBACK: "Feedback"}

TIMEOUT = 30
MAX_NAME_CHARS = 100
MAX_MESSAGE_CHARS = 5000
MAX_SENT_CHARS = 45_000  # A cell of the form's sheet holds 50,000.
MAX_LOG_BYTES = 200_000  # How much of the end of the log file is read.
MAX_LOG_CHARS = 30_000  # How much of it goes into a report.
MAX_ADDRESS_MESSAGE = 5500  # A longer address than GitHub takes would just fail.
REPORT_FOLDER = os.path.join(APP_DOCUMENTS_DIR, "Reports")

# Keys of online services, should one ever end up in the log.
_SECRETS = re.compile(r"(AIza[\w\-]{20,}|sk-[\w\-]{16,}|(?<=[?&]key=)[\w\-]{8,}|(?<=Bearer )[\w\-.]{12,})")


def clean(text: str) -> str:
    """The text without the Windows user name in file paths, and without anything that looks like the key of an online service."""
    text = re.sub(r"(?i)([A-Z]:(?:\\\\|\\|/)Users(?:\\\\|\\|/))[^\\/\r\n\"']+", lambda found: found.group(1) + "<user>", text)
    home = os.path.expanduser("~")
    if len(home) > 3:
        text = text.replace(home, "<home>").replace(home.replace("\\", "/"), "<home>")
    return _SECRETS.sub("<key>", text)


def _log_tail(path: str, most: int) -> str:
    try:
        with open(path, "rb") as handle:
            handle.seek(0, os.SEEK_END)
            handle.seek(max(0, handle.tell() - most))
            return handle.read().decode("utf-8", errors="replace")
    except OSError:
        return ""


def debug_log(path: str = LOG_PATH) -> str:
    """The newest part of the log, cleaned (see clean)."""
    log = clean(_log_tail(path, MAX_LOG_BYTES)).strip()
    if len(log) > MAX_LOG_CHARS:
        log = "[... older lines left out ...]\n" + log[-MAX_LOG_CHARS:].split("\n", 1)[-1]
    return log or "(the log is empty)"


# -- the parts that can be put into a message, each between a line that starts it and one that ends it ---------------

SYSTEM_REPORT = "System Report"
DEBUG_LOG = "Debug Log"


def _marks(title: str) -> tuple[str, str]:
    return f"-------- {title} --------", f"-------- End of {title} --------"


def section(title: str, body: str) -> str:
    start, end = _marks(title)
    return f"{start}\n{body.strip()}\n{end}"


def take_section(text: str, title: str) -> tuple[str, str | None]:
    """(the text without that part, what the part holds or None when the text has no such part). A part whose end line was deleted
    runs to the end of the text."""
    start, end = _marks(title)
    first = text.find(start)
    if first < 0:
        return text, None
    last = text.find(end, first)
    body = text[first + len(start):last if last >= 0 else len(text)].strip()
    after = text[last + len(end):] if last >= 0 else ""
    rest = "\n\n".join(part for part in (text[:first].rstrip(), after.strip()) if part)
    return rest, body


def own_words(text: str) -> str:
    """What the person wrote themselves: the message without the parts that were put into it."""
    return take_section(take_section(text, SYSTEM_REPORT)[0], DEBUG_LOG)[0].strip()


def contact_words(name: str, contact: str) -> str:
    return f"{name.strip()} | {contact.strip()}" if contact.strip() else name.strip()


def message_words(message: str) -> str:
    """The message as it is sent to the form: what the person wrote, the app's version, then the parts that are in the message."""
    parts = [own_words(message)[:MAX_MESSAGE_CHARS], f"Version: {APP_TITLE} {APP_VERSION}"]
    for title in (SYSTEM_REPORT, DEBUG_LOG):
        body = take_section(message, title)[1]
        if body is not None:
            parts.append(section(title, body))
    text = "\n\n".join(parts)
    if len(text) > MAX_SENT_CHARS:  # The start (what was written) and as much of the end (the newest of the log) as fits.
        mark = "\n[... older lines left out ...]\n"
        head = min(len(parts[0]) + 3000, MAX_SENT_CHARS // 2)
        text = text[:head] + mark + text[-(MAX_SENT_CHARS - head - len(mark)):]
    return text


KIND_CRASH = "crash"
# The form takes only the answers it lists. "Bug" until the form has an answer of its own for crashes, named in private_config.py.
_FORM_KINDS[KIND_CRASH] = FEEDBACK_FORM_FIELDS.get("crash_answer", "Bug")
_TITLE_KINDS[KIND_CRASH] = "Crash"
NO_NAME = "Not given"  # A crash report is sent without asking who it is from.


def crash_message(summary: str, log: str) -> str:
    """The message of a crash report: what went wrong, and the log under it."""
    return f"{summary}\n\n{section(DEBUG_LOG, log)}"


def send_to_form(kind: str, name: str, contact: str, heard: str, message: str) -> None:
    """Sends the report to the feedback form. Raises OSError (with words that can be shown) when it didn't go through."""
    if not FORM_URL:
        raise OSError("There is no feedback form in this version")
    values = {FIELD_KIND: _FORM_KINDS[kind], FIELD_CONTACT: contact_words(name, contact), FIELD_MESSAGE: message_words(message)}
    if heard.strip():
        values[FIELD_HEARD] = heard.strip()
    data = urllib.parse.urlencode(values).encode("utf-8")
    request = urllib.request.Request(FORM_URL, data=data, method="POST", headers={"User-Agent": web.USER_AGENT})
    try:
        with web.urlopen(request, TIMEOUT) as response:
            response.read(1000)
    except urllib.error.HTTPError as error:
        raise OSError(f"The form did not take it (error {error.code})") from error
    except (urllib.error.URLError, TimeoutError) as error:
        raise OSError(f"Couldn't reach the form{web.explain(error)}. Check your internet connection") from error


MAX_ADDRESS_LENGTH = 7000  # The whole address, as written out. GitHub refuses a longer one.


def issue_address(kind: str, name: str, contact: str, message: str) -> tuple[str, bool]:
    """The address of a new GitHub issue with the message filled in, and whether the log in it had to be cut short (an address can only
    hold so much: the end of the log is kept, since that is where the trouble usually is). The caller puts the whole log on the
    clipboard when it was cut."""
    words = own_words(message)
    title = f"{_TITLE_KINDS[kind]}: {words.splitlines()[0][:60] if words else ''}"
    body = f"{words}\n\nFrom: {contact_words(name, contact)}\nVersion: {APP_TITLE} {APP_VERSION}"
    report = take_section(message, SYSTEM_REPORT)[1]
    if report is not None:
        body += "\n\n" + section(SYSTEM_REPORT, report)
    body = body[:MAX_ADDRESS_MESSAGE]
    log = take_section(message, DEBUG_LOG)[1]

    def address(text: str) -> str:
        return f"{ISSUES_URL}/new?" + urllib.parse.urlencode({"title": title, "body": text})

    if log is None:
        return address(body), False
    log = log.strip()

    def with_log(piece: str, cut: bool) -> str:
        head = "Debug log (the end of it)" if cut else "Debug log"
        return f"{body}\n\n<details><summary>{head}</summary>\n\n```\n{piece}\n```\n</details>\n"

    if len(address(with_log(log, False))) <= MAX_ADDRESS_LENGTH:
        return address(with_log(log, False)), False
    low, high = 0, len(log)  # The longest end of the log that still fits.
    while low < high:
        middle = (low + high + 1) // 2
        if len(address(with_log(log[-middle:], True))) <= MAX_ADDRESS_LENGTH:
            low = middle
        else:
            high = middle - 1
    return address(with_log(log[len(log) - low:], True)), True

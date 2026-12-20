"""Startup logging: makes sure nothing fails silently. Call setup_logging()
once, at the very start of main(), before QApplication is even constructed.

Without this, an uncaught exception on a background thread (e.g. the OCR
thread) is swallowed by Python entirely, and a crash inside a Qt-overridden
method (paintEvent, a mouse handler, a slot) can print nothing useful to a
console that closes the instant the process exits. This routes all three
(main-thread exceptions, background-thread exceptions, and Qt's own internal
warnings) to both the console and a persistent log file, so a crash always
leaves a real trace to read afterward.

None of that covers a genuine low-level crash (a segfault, a native stack
overflow) - those happen below Python's own exception machinery, so
sys.excepthook never runs at all. faulthandler.enable() is the actual tool
for that case: it installs a signal-level handler that prints which Python
frame was executing at the moment of the fault, even when nothing else gets
a chance to run.
"""
import faulthandler
import logging
import logging.handlers
import os
import sys
import tempfile
import threading
import time

from constants import APP_DOCUMENTS_DIR

LOG_PATH = os.path.join(APP_DOCUMENTS_DIR, "debug.log")
# The last session's log, kept when the program starts again: a crash closes the program, and
# its log is what's needed afterwards. Only one session back.
PREVIOUS_LOG_PATH = os.path.join(APP_DOCUMENTS_DIR, "debug.previous.log")
# One session's log stops growing here (the part before it moves to debug.log.1).
MAX_LOG_BYTES = 3_000_000
CRASH_PATH = os.path.join(APP_DOCUMENTS_DIR, "crash.log")

# Libraries that say a lot at DEBUG: kept quiet even with "Detailed log" on.
_NOISY = ("PIL", "asyncio", "urllib3", "matplotlib", "comtypes", "numba")


def set_detailed(on: bool) -> None:
    """The extra messages (hotkeys registered, errors that were ignored, and so on) are logged while on."""
    logging.getLogger().setLevel(logging.DEBUG if on else logging.INFO)
    for name in _NOISY:
        logging.getLogger(name).setLevel(logging.INFO)


def _last_run_ended_normally() -> bool:
    """Whether the log of the last run says the program ended (it doesn't after a crash). True when there is
    no log from before."""
    try:
        with open(LOG_PATH, "rb") as handle:
            handle.seek(0, os.SEEK_END)
            handle.seek(max(0, handle.tell() - 2000))
            return b"The program has ended" in handle.read()
    except OSError:
        return True


def _crash_of_last_run() -> bool:
    """Whether the last run left signs of a crash: a trace in crash.log, or an error nobody caught in its log. A run that was only
    stopped from outside (Task Manager, the computer turned off) has neither. Call it after this run's line is in crash.log and
    before the log is renamed."""
    try:
        with open(CRASH_PATH, encoding="utf-8", errors="replace") as handle:
            runs = handle.read()[-20000:].split("--- started ")
        if len(runs) > 2 and "most recent call first" in runs[-2]:
            return True
        with open(LOG_PATH, "rb") as handle:
            handle.seek(max(0, handle.seek(0, os.SEEK_END) - 20000))
            return b"Uncaught exception" in handle.read()
    except OSError:
        return False


# Whether the program crashed the last time it ran (set by setup_logging).
last_run_crashed = False

# Kept open for as long as the program runs: faulthandler writes to it from inside a crash.
_crash_file = None


def _open_in_data_folder(opener, path: str, problems: list[str]):
    """opener(path), tried a few times, then with the file in the temporary folder instead: a log that can't be
    written must never stop the program from starting. None when neither place works."""
    spare = os.path.join(tempfile.gettempdir(), "GameTextReader-" + os.path.basename(path))
    # Windows can refuse a new file for a moment right after the old one of that name was renamed.
    for attempt, place in enumerate((path, path, path, spare)):
        if attempt:
            time.sleep(0.2)
        try:
            os.makedirs(os.path.dirname(place), exist_ok=True)
            return opener(place)
        except OSError as error:
            problems.append(f"Couldn't open {place}: {error!r}. Its folder exists: {os.path.isdir(os.path.dirname(place))}")
    return None


def setup_logging() -> None:
    global _crash_file, last_run_crashed
    problems: list[str] = []

    # faulthandler needs a real OS file descriptor (it writes from inside a signal handler), so it can't
    # also be routed through the FileHandler below.
    # The trace always goes to crash.log (a console window closes, or is hard to copy from, and a crash
    # is the one thing that has to be readable afterwards). Each run starts it with a line, so
    # a trace is easy to tell from the one before.
    _crash_file = _open_in_data_folder(lambda path: open(path, "a", encoding="utf-8"), CRASH_PATH, problems)
    if _crash_file is not None:
        _crash_file.write(f"--- started {time.strftime('%Y-%m-%d %H:%M:%S')} ---\n")
        _crash_file.flush()
        faulthandler.enable(file=_crash_file, all_threads=True)
    ended_normally = _last_run_ended_normally()
    last_run_crashed = not ended_normally and _crash_of_last_run()

    try:
        if os.path.exists(LOG_PATH):
            os.replace(LOG_PATH, PREVIOUS_LOG_PATH)
    except OSError:
        pass  # Another copy of the program has it open: this one adds to it.
    handlers: list[logging.Handler] = []
    if sys.stdout is not None:  # None without a console.
        handlers.append(logging.StreamHandler(sys.stdout))
    log_file = _open_in_data_folder(
        lambda path: logging.handlers.RotatingFileHandler(path, maxBytes=MAX_LOG_BYTES, backupCount=1, encoding="utf-8"),
        LOG_PATH, problems,
    )
    if log_file is not None:
        handlers.append(log_file)
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=handlers,
    )
    for problem in problems:
        logging.warning(problem)

    def log_uncaught_exception(exc_type, exc_value, exc_tb) -> None:
        logging.critical("Uncaught exception on the main thread", exc_info=(exc_type, exc_value, exc_tb))
        sys.__excepthook__(exc_type, exc_value, exc_tb)

    sys.excepthook = log_uncaught_exception

    def log_uncaught_thread_exception(args: threading.ExceptHookArgs) -> None:
        thread_name = args.thread.name if args.thread is not None else "?"
        logging.critical(
            f"Uncaught exception on background thread '{thread_name}'",
            exc_info=(args.exc_type, args.exc_value, args.exc_traceback),
        )

    threading.excepthook = log_uncaught_thread_exception

    from PySide6.QtCore import QtMsgType, qInstallMessageHandler

    _QT_LEVELS = {
        QtMsgType.QtDebugMsg: logging.DEBUG,
        QtMsgType.QtInfoMsg: logging.INFO,
        QtMsgType.QtWarningMsg: logging.WARNING,
        QtMsgType.QtCriticalMsg: logging.ERROR,
        QtMsgType.QtFatalMsg: logging.CRITICAL,
    }

    def qt_message_handler(msg_type, context, message) -> None:
        logging.log(_QT_LEVELS.get(msg_type, logging.WARNING), f"[Qt] {message}")

    qInstallMessageHandler(qt_message_handler)

    # Also kept in memory for the Debug Console (File > Debug Console).
    from services.system.debug_log_service import debug_log

    debug_log.install()

    logging.info(f"Logging started - full log also written to {log_file.baseFilename if log_file else 'no file'}")
    if not ended_normally:
        logging.warning(
            "The last run did not end normally: it probably crashed. Its log is debug.previous.log, "
            "and what Python was doing at the crash is at the end of crash.log."
        )

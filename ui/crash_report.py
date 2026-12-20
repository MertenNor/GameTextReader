"""When the program hits an error nobody caught: it is written to the log (as before), and a small window offers to send a report with the
log, instead of leaving the person with a program that quietly stopped doing something. It comes at most three times in a run and not more
than once a minute, so one problem that repeats does not bury the screen."""
import logging
import re
import sys
import threading
import time
from types import TracebackType

from PySide6.QtCore import QObject, Signal
from PySide6.QtWidgets import QMessageBox, QWidget

from logging_config import CRASH_PATH, LOG_PATH, PREVIOUS_LOG_PATH
from services.system import report_service
from ui.help.report_dialog import SubmitDialog, open_github

MOST_PER_RUN = 3
MIN_SECONDS_BETWEEN = 60


def _without_paths(text: str) -> str:
    """The words of an error with the folders of files taken out (only the file name stays), so a name in a path is not shown."""
    return re.sub(r"(?:[A-Za-z]:)?(?:[\\/][^\\/\s'\"]+)+[\\/]([^\\/\s'\"]+)", r"\1", text)


class CrashReporter(QObject):
    _problem = Signal(str)  # Carries the words from whatever thread the error came from to the window's own thread.

    def __init__(self, window: QWidget) -> None:
        super().__init__(window)
        self._window = window
        self._shown = 0
        self._last = 0.0
        self._open = False
        self._previous_hook = sys.excepthook
        self._problem.connect(self._show)

    def install(self) -> None:
        sys.excepthook = self._on_error
        threading.excepthook = lambda args: self._on_error(args.exc_type, args.exc_value, args.exc_traceback)

    def _on_error(self, kind: type[BaseException], value: BaseException, tb: TracebackType | None) -> None:
        if issubclass(kind, RuntimeError) and "Signal source has been deleted" in str(value):
            # A background job finished after the window it was to report to had closed: nothing is wrong.
            logging.getLogger(__name__).debug("A background result arrived after its window closed")
            return
        if issubclass(kind, (KeyboardInterrupt, SystemExit)):
            self._previous_hook(kind, value, tb)
            return
        logging.error("Unhandled error", exc_info=(kind, value, tb))
        try:
            self._problem.emit(_without_paths(f"{kind.__name__}: {value}")[:300])
        except RuntimeError:
            pass  # The window is gone (the program is closing).

    def _show(self, summary: str) -> None:
        now = time.monotonic()
        if self._open or self._shown >= MOST_PER_RUN or now - self._last < MIN_SECONDS_BETWEEN:
            return
        if not self._window.isActiveWindow():
            return  # Only logged: a window must not come up over a game or another program the person is in.
        self._shown += 1
        self._last = now
        self._ask("Something Went Wrong", f"GameTextReader ran into a problem. It may keep working.\n\n{summary}",
                  f"The program reported an error:\n{summary}", LOG_PATH)

    def ask_about_last_run(self) -> None:
        """At the start after a crash: offers to send a report with that run's log."""
        self._ask("GameTextReader Closed Unexpectedly", "GameTextReader closed unexpectedly the last time it ran.",
                  "The program closed unexpectedly.", PREVIOUS_LOG_PATH)

    def _ask(self, title: str, words: str, summary: str, log_path: str) -> None:
        if self._open:
            return
        self._open = True
        try:
            box = QMessageBox(
                QMessageBox.Icon.Warning, title,
                f"{words}\n\nA report includes the debug log, which can contain text read from your screen. You see all of it "
                "before anything is sent.", QMessageBox.StandardButton.NoButton, self._window)
            send = box.addButton("Send Report...", QMessageBox.ButtonRole.AcceptRole)
            box.addButton("Not Now", QMessageBox.ButtonRole.RejectRole)
            box.setDefaultButton(send)
            box.exec()
            if box.clickedButton() is send:
                self._send(summary, log_path)
        except Exception:  # noqa: BLE001 - the window that reports errors must not make one of its own
            logging.exception("The error window itself failed")
        finally:
            self._open = False

    def _send(self, summary: str, log_path: str) -> None:
        """What will be sent, with the choice of the developer's form or GitHub."""
        log = report_service.debug_log(log_path)
        if log_path == PREVIOUS_LOG_PATH:  # What Python was doing at a hard crash is only in the crash file.
            log += "\n\n" + report_service.debug_log(CRASH_PATH)
        kind, name = report_service.KIND_CRASH, report_service.NO_NAME
        message = report_service.crash_message(summary, log)
        SubmitDialog(
            report_service.message_words(message), lambda: report_service.send_to_form(kind, name, "", "", message),
            lambda: open_github(kind, name, "", message), self._window, has_log=True,
        ).exec()


def install(window: QWidget) -> CrashReporter:
    reporter = CrashReporter(window)
    reporter.install()
    return reporter

"""Hands a call from a background thread back to the Qt main thread, the
only thread allowed to touch widgets (or the speech engine, which was
created there)."""
from collections.abc import Callable

from PySide6.QtCore import QObject, Signal, Slot


class _MainThreadInvoker(QObject):
    call = Signal(object)

    def __init__(self) -> None:
        super().__init__()
        # A method of this object (not a lambda), so Qt queues it onto the
        # thread this object lives on rather than running it on the
        # emitting thread.
        self.call.connect(self._run)

    @Slot(object)
    def _run(self, function: Callable[[], None]) -> None:
        function()


# Created on import, which happens on the main thread, so the signal's
# receiver lives there and emitting from another thread queues the call.
_invoker = _MainThreadInvoker()


def run_on_main_thread(function: Callable[[], None]) -> None:
    _invoker.call.emit(function)

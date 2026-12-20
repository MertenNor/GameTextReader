"""Runs slow work (OCR) off the main thread, one job at a time and in the
order submitted, so reads never overlap or finish out of order. No Qt/UI
code here: the callbacks run on the worker thread, so a UI caller hands
the result back to its own thread itself.
"""
from collections.abc import Callable
from concurrent.futures import ThreadPoolExecutor
from typing import TypeVar

T = TypeVar("T")


class BackgroundRunner:
    def __init__(self) -> None:
        self._executor = ThreadPoolExecutor(max_workers=1, thread_name_prefix="background")

    def submit(
        self,
        job: Callable[[], T],
        on_done: Callable[[T], None],
        on_error: Callable[[Exception], None],
    ) -> None:
        def run() -> None:
            try:
                result = job()
            except Exception as error:  # noqa: BLE001 - handed to on_error, never lost
                on_error(error)
                return
            on_done(result)

        self._executor.submit(run)

    def shutdown(self) -> None:
        """Finish nothing new; the current job may still complete."""
        self._executor.shutdown(wait=False, cancel_futures=True)

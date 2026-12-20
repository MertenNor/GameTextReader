"""Putting another version into a downloaded layout, for the buttons that do it (My Layouts and the Layout Browser): gets what is
needed from the internet in the background, asks what to keep when you changed the layout (UpdateMergeDialog), and says how it went.
The work is in services/layouts/layout_update_merge_service.py and layout_library_service.py; this only joins them to the window."""
import logging
import threading

from PySide6.QtCore import QObject, Signal
from PySide6.QtWidgets import QWidget

from services.layouts import layout_library_service, layout_update_merge_service as merge
from services.layouts.layout_catalog_service import CatalogEntry
from ui.layouts.update_merge_dialog import MERGE, UpdateMergeDialog


class UpdateFlow(QObject):
    # (the path, "" or what went wrong): it is done.
    finished = Signal(str, str)
    # It was stopped in the window: nothing was changed.
    cancelled = Signal(str)
    # Merge was pressed: the merged layout is for the program to open (not saved), with a PendingMerge.
    merge_ready = Signal(object)
    _plan_ready = Signal(object, str)
    _done = Signal(str, str)

    def __init__(self, window: QWidget) -> None:
        super().__init__(window)
        self._window = window
        self._job: tuple[str, CatalogEntry, int, int | None] | None = None
        self._plan_ready.connect(self._on_plan)
        self._done.connect(self._finish)

    def busy(self) -> bool:
        return self._job is not None

    def start(self, path: str, entry: CatalogEntry, have: int, version: int | None = None) -> None:
        """Puts `version` (the newest when None) of the shared layout into the file at `path`, which has version `have`."""
        if self._job is not None:
            return
        self._job = (path, entry, have, version)

        def work() -> None:
            try:
                plan = merge.prepare(path, entry, have, version)
            except OSError as error:
                self._plan_ready.emit(None, str(error) or "Couldn't get the layout")
                return
            except Exception:  # A layout file that can't be read: the plain replace is still possible.
                logging.getLogger(__name__).warning("Couldn't compare a layout for an update", exc_info=True)
                self._plan_ready.emit(None, "")
                return
            self._plan_ready.emit(plan, "")

        threading.Thread(target=work, daemon=True).start()

    def _on_plan(self, plan, error: str) -> None:
        path, entry, have, version = self._job
        if error:
            self._job = None
            self.finished.emit(path, f"Couldn't update it: {error}")
            return
        if plan is None:
            self._replace(path, entry, version)
            return
        dialog = UpdateMergeDialog(self._window, plan)
        dialog.exec()
        if dialog.action == MERGE:
            self._job = None
            self.merge_ready.emit(merge.PendingMerge(plan, dialog.picks(), path, entry, version or entry.version))
        elif dialog.action:
            self._replace(path, entry, version)
        else:
            self._job = None
            self.cancelled.emit(path)

    def _replace(self, path: str, entry: CatalogEntry, version: int | None) -> None:
        """The file is replaced by the version as it is."""

        def work() -> None:
            try:
                layout_library_service.update_download(path, entry, version)
            except OSError as error:
                self._done.emit(path, f"Couldn't update it: {error}")
                return
            self._done.emit(path, "")

        threading.Thread(target=work, daemon=True).start()

    def _finish(self, path: str, error: str) -> None:
        self._job = None
        self.finished.emit(path, error)

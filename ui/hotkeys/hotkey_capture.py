"""The "press your new hotkey" flow behind every HotkeyButton: show the
capture dialog, listen, refuse a hotkey something else already uses, then
hand the new one to whoever owns the button. Lives here once so every
hotkey button in the app behaves the same."""
import logging
from collections.abc import Callable

from PySide6.QtCore import QObject, QPoint, Qt, QTimer, Signal
from PySide6.QtWidgets import QMenu, QWidget

from services.hotkeys.hotkey_service import HotkeyService, alternatives, join_alternatives
from ui.hotkeys.hotkey_button import CAPTURING_LABEL, HotkeyButton, split_hotkey
from ui.hotkeys.hotkey_capture_dialog import HotkeyCaptureDialog
from ui.hotkeys.hotkey_conflict_dialog import ANOTHER, USE, HotkeyConflictDialog


class HotkeyPicker(QObject):
    """Asks for one hotkey and only reports it: nothing is registered or checked against other hotkeys. For writing a hotkey
    down somewhere (a description), not for setting one."""

    picked = Signal(str)  # The hotkey, as the hotkey service writes it.
    _captured = Signal(object)
    _progress = Signal(str)

    def __init__(self, hotkey_service: HotkeyService, parent_window: QWidget) -> None:
        super().__init__(parent_window)
        self._hotkey_service = hotkey_service
        self._window = parent_window
        self._dialog: HotkeyCaptureDialog | None = None
        self._captured.connect(self._on_captured)
        self._progress.connect(self._on_progress)

    def start(self, title: str, instructions: str) -> None:
        if self._dialog is not None:
            return
        dialog = HotkeyCaptureDialog("", self._window, title=title, instructions=instructions)
        self._dialog = dialog
        cancel = self._hotkey_service.capture_next(
            lambda hotkey: self._captured.emit(hotkey),
            allow_mouse=self._hotkey_service.allow_mouse_left_right,
            on_progress=lambda text: self._progress.emit(text),
        )
        dialog.finished.connect(lambda _: cancel())
        dialog.show()

    def _on_progress(self, text: str) -> None:
        if self._dialog is not None:
            self._dialog.set_progress(text or "")

    def _on_captured(self, hotkey: str | None) -> None:
        dialog, self._dialog = self._dialog, None
        if dialog is not None:
            dialog.close()
            dialog.deleteLater()
        if hotkey:
            self.picked.emit(hotkey)


class HotkeyCapture(QObject):
    # The hotkey service reports on its own thread; these carry the result
    # back onto the Qt thread before any widget is touched.
    _captured = Signal(object)
    _progress = Signal(str)
    # The hotkey was set, changed or removed, or kept as it was: whatever shows it can look again.
    finished = Signal()

    def __init__(
        self,
        hotkey_service: HotkeyService,
        button: HotkeyButton,
        name: Callable[[], str],
        current_hotkey: Callable[[], str | None],
        on_new_hotkey: Callable[[str], None],
        parent: QObject | None = None,
        on_clear_hotkey: Callable[[], None] | None = None,
    ) -> None:
        """name: what the hotkey is for, shown in the dialog title.
        current_hotkey: the hotkey the button shows right now (or None).
        on_new_hotkey: called with a newly captured, conflict-free hotkey;
        it registers it and stores it, and the button then shows it.
        on_clear_hotkey: called when the user unbinds the hotkey in the dialog (which offers that only while
        there is a hotkey and this is given)."""
        super().__init__(parent)
        self._hotkey_service = hotkey_service
        self._button = button
        self._name = name
        self._current_hotkey = current_hotkey
        self._on_new_hotkey = on_new_hotkey
        self._on_clear_hotkey = on_clear_hotkey
        self._dialog: HotkeyCaptureDialog | None = None
        # What the capture dialog (and the conflict question) opened on top of.
        self._dialog_parent: QWidget | None = None
        # Whether the next key is added to the hotkey (Add Key) instead of replacing it.
        self._adding = False
        # Remove a Key was pressed: listening has stopped, and the dialog stays to pick the keys to take away.
        self._removing = False

        self._captured.connect(self._on_captured)
        self._progress.connect(self._on_progress)
        button.clicked.connect(lambda: self.start())
        # Right-click: Set New Hotkey, Remove a Key and Unbind Hotkey, without opening the window first.
        button.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        button.customContextMenuRequested.connect(lambda position: self.show_menu(button.mapToGlobal(position)))

    def show_menu(self, global_position: QPoint, dialog_parent: QWidget | None = None) -> None:
        """The right-click menu of a hotkey button (this one's own, or one that shows the same hotkey elsewhere):
        a new hotkey, taking some of its keys away, or taking it away altogether."""
        current = self._current_hotkey()
        menu = QMenu(self._button)
        menu.addAction("Set New Hotkey").triggered.connect(lambda: self.start(dialog_parent))
        if current and sum(len(split_hotkey(one)) for one in alternatives(current)) > 1:
            menu.addAction("Remove a Key").triggered.connect(lambda: self.start(dialog_parent, remove_keys=True))
        if current and self._on_clear_hotkey is not None:
            menu.addAction("Unbind Hotkey").triggered.connect(self._unbind_now)
        menu.exec(global_position)

    def _unbind_now(self) -> None:
        """Unbind Hotkey from the menu: the hotkey is taken away without opening the window."""
        logging.info("Hotkey for %s unbound", self._name())
        if self._on_clear_hotkey is not None:
            self._on_clear_hotkey()
        self._show_current()

    def start(self, dialog_parent: QWidget | None = None, remove_keys: bool = False) -> None:
        """dialog_parent: what the capture dialog should open on top of
        (defaults to the button's own window) - matters when that window
        is hidden behind a topmost overlay the dialog needs to sit above."""
        if self._dialog is not None:
            return
        self._dialog_parent = dialog_parent
        self._adding = False
        self._button.setEnabled(False)
        self._button.set_label(CAPTURING_LABEL)

        can_unbind = self._on_clear_hotkey is not None and self._current_hotkey() is not None
        dialog = HotkeyCaptureDialog(
            self._name(), dialog_parent or self._button.window(), can_unbind, alternatives(self._current_hotkey())
        )
        dialog.unbind_requested.connect(self._on_unbind)
        dialog.add_requested.connect(self._on_add_requested)
        dialog.remove_requested.connect(self._on_remove_requested)
        dialog.remove_confirmed.connect(self._on_remove_confirmed)
        self._dialog = dialog
        cancel = self._hotkey_service.capture_next(
            lambda hotkey: self._captured.emit(hotkey),
            allow_mouse=self._hotkey_service.allow_mouse_left_right,
            on_progress=lambda text: self._progress.emit(text),
        )
        dialog.finished.connect(lambda _: cancel())
        dialog.finished.connect(lambda _, dialog=dialog: self._on_dialog_closed(dialog))
        self._stop_listening = cancel
        dialog.show()
        if remove_keys:
            dialog.show_remove_view()

    def _resolve_conflict(self, hotkey: str) -> None:
        """The hotkey is already used: says by what, and lets the user take it over, keep it as it is, or pick another."""
        owner = self._hotkey_service.owner_name(hotkey) or "something else"
        logging.info("Hotkey %s for %s is already used by %s", hotkey, self._name(), owner)
        dialog = HotkeyConflictDialog(hotkey, owner, self._name(), self._dialog_parent or self._button.window())
        dialog.exec()
        choice = dialog.choice
        if choice == USE:
            self._hotkey_service.take_away(hotkey)
            logging.info("Hotkey %s taken from %s for %s", hotkey, owner, self._name())
            self._apply(hotkey)
        self._show_current()
        if choice == ANOTHER:
            QTimer.singleShot(0, lambda: self.start(self._dialog_parent))

    def _on_add_requested(self) -> None:
        self._adding = True

    def _on_dialog_closed(self, dialog: HotkeyCaptureDialog) -> None:
        """The dialog was closed (Esc, or after Remove a Key was left): the next capture may start."""
        if self._removing and self._dialog is dialog:
            self._dialog = None
            self._removing = False
            self._button.setEnabled(True)
            self._show_current()

    def _on_remove_requested(self) -> None:
        """Remove a Key: the dialog shows the keys to pick from, so no key press is waited for now."""
        self._removing = True
        self._button.setEnabled(True)
        stop = getattr(self, "_stop_listening", None)
        if stop is not None:
            stop()

    def _on_remove_confirmed(self, kept: list[str]) -> None:
        """Change after picking keys to take away: the keys that are kept are the hotkey now."""
        self._removing = False
        dialog, self._dialog = self._dialog, None
        if dialog is not None:
            dialog.close()
            dialog.deleteLater()
        if kept:
            logging.info("Hotkey for %s now %s (keys taken away)", self._name(), kept)
            self._on_new_hotkey(join_alternatives(kept))
        elif self._on_clear_hotkey is not None:
            self._on_clear_hotkey()
        self._show_current()
        self._button.setFocus()

    def _on_unbind(self) -> None:
        self._button.setEnabled(True)
        # Let go of the dialog first: closing it ends the capture, which also clears self._dialog.
        dialog, self._dialog = self._dialog, None
        if dialog is not None:
            dialog.close()
            dialog.deleteLater()
        logging.info("Hotkey for %s unbound", self._name())
        if self._on_clear_hotkey is not None:
            self._on_clear_hotkey()
        self._show_current()
        self._button.setFocus()

    def _on_progress(self, combo_text: str) -> None:
        if self._dialog is not None:
            self._dialog.set_progress(combo_text or "")

    def _on_captured(self, hotkey: str | None) -> None:
        if self._removing and hotkey is None:
            return  # Listening was stopped for Remove a Key: the dialog stays open to pick the keys.
        self._button.setEnabled(True)
        if self._dialog is not None:
            self._dialog.close()
            self._dialog.deleteLater()
            self._dialog = None

        mine = alternatives(self._current_hotkey())
        if hotkey is not None and hotkey not in mine and self._hotkey_service.is_registered(hotkey):
            self._resolve_conflict(hotkey)
            return
        if hotkey is not None:
            self._apply(hotkey)
        self._show_current()

    def _apply(self, hotkey: str) -> None:
        """The captured hotkey replaces the hotkeys of this one, or (Add Key) joins them."""
        mine = alternatives(self._current_hotkey())
        new = join_alternatives([*mine, hotkey] if self._adding and hotkey not in mine else mine if self._adding else [hotkey])
        self._adding = False
        if new != self._current_hotkey():
            logging.info("Hotkey for %s set to %s", self._name(), new)
            self._on_new_hotkey(new)

    def _show_current(self) -> None:
        self._button.set_hotkey(self._current_hotkey(), self._button.empty_label)
        self.finished.emit()

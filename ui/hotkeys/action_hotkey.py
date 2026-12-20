"""A hotkey button for one action (Stop Reading, a combo...): pressing the
button sets the hotkey, pressing the hotkey anywhere emits triggered on the
Qt thread. Keeps registering/unregistering in one place."""
from collections.abc import Callable

from PySide6.QtCore import QObject, Signal
from PySide6.QtWidgets import QWidget

from services.hotkeys.hotkey_service import HotkeyService, without
from ui.hotkeys.hotkey_button import DEFAULT_HOTKEY_LABEL, HotkeyButton
from ui.hotkeys.hotkey_capture import HotkeyCapture


class ActionHotkey(QObject):
    # The hotkey was pressed (carried over from the hotkey service's thread).
    triggered = Signal()
    # The user set a new hotkey with the button.
    changed = Signal()

    def __init__(
        self,
        hotkey_service: HotkeyService,
        name: Callable[[], str],
        parent: QWidget,
        description: str = "",
        empty_label: str = DEFAULT_HOTKEY_LABEL,
    ) -> None:
        """name: what the hotkey is for, e.g. "Stop Reading". empty_label: what the button says with no hotkey."""
        super().__init__(parent)
        self._hotkey_service = hotkey_service
        self._name = name
        self.hotkey: str | None = None
        self.button = HotkeyButton(empty_label, parent)
        self.button.setAccessibleDescription(description)
        self._capture = HotkeyCapture(
            hotkey_service,
            self.button,
            name=name,
            current_hotkey=lambda: self.hotkey,
            on_new_hotkey=self._on_new_hotkey,
            parent=self,
            on_clear_hotkey=self._on_clear_hotkey,
        )
        self.update_name()

    @property
    def capture(self) -> HotkeyCapture:
        """The flow that sets the hotkey (also started from other places, like the All Hotkeys panel)."""
        return self._capture

    def update_name(self) -> None:
        """Call after what name() returns has changed."""
        self.button.setAccessibleName(f"Hotkey for {self._name()}")

    def set_hotkey(self, hotkey: str | None) -> None:
        """None clears it. If it can't be registered, there's no hotkey."""
        if self.hotkey is not None:
            self._hotkey_service.unregister(self.hotkey)
            self.hotkey = None
        if hotkey is not None and self._hotkey_service.register(hotkey, self.triggered.emit, self._name, self._on_taken):
            self.hotkey = hotkey
        self.button.set_hotkey(self.hotkey, self.button.empty_label)

    def _on_new_hotkey(self, hotkey: str) -> None:
        self.set_hotkey(hotkey)
        self.changed.emit()

    def _on_taken(self, taken: str) -> None:
        """The user gave one of this hotkey's keys to something else: the others stay."""
        self.set_hotkey(without(self.hotkey, taken))
        self.changed.emit()

    def _on_clear_hotkey(self) -> None:
        self.set_hotkey(None)
        self.changed.emit()

"""The small window that shows the keys being held while a new hotkey is captured."""
from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import QDialog, QHBoxLayout, QLabel, QPushButton, QVBoxLayout, QWidget

from ui.hotkeys.hotkey_button import HotkeyButton, format_hotkey, split_hotkey

PLACEHOLDER_TEXT = "..."
# A key picked to be taken away: tinted red, like the other buttons that remove something.
REMOVING_STYLE = "QPushButton:checked { background-color: #f0d9d9; border: 2px solid #c0392b; }"


class HotkeyCaptureDialog(QDialog):
    """Small popup shown while capturing a hotkey: live keys, closes on release."""

    # The Unbind Hotkey button was pressed.
    unbind_requested = Signal()
    # The Add Key button was pressed: the next key is added to the hotkey instead of replacing it.
    add_requested = Signal()
    # The Remove a Key button was pressed: the keys of the hotkey are shown to pick from, and capturing stops.
    remove_requested = Signal()
    # The keys picked to go away were confirmed: the hotkeys that are left (never none: that is Unbind Hotkey).
    remove_confirmed = Signal(object)

    def __init__(
        self, area_name: str, parent: QWidget | None = None, can_unbind: bool = False, keys: list[str] | None = None,
        title: str | None = None, instructions: str | None = None,
    ) -> None:
        """can_unbind: there is a hotkey now, and the dialog offers to take it away. keys: the keys that do the same
        thing now; with more than one, the dialog also offers to remove some of them. title and instructions: words of its own,
        for a window that is not setting the hotkey of something."""
        super().__init__(parent)
        self._keys_now = list(keys or [])
        self._area_name = area_name

        self.setWindowTitle(title or f"Set Hotkey for {area_name}")
        self.setWindowFlag(Qt.WindowType.WindowStaysOnTopHint, True)
        # Something can be taken away when there are several hotkeys, or a combination of several keys.
        can_remove = sum(len(split_hotkey(one)) for one in self._keys_now) > 1
        self.setFixedSize(430 if can_remove else 320, 190 if can_unbind else 150)

        self._layout = QVBoxLayout(self)
        layout = self._layout
        layout.setAlignment(Qt.AlignmentFlag.AlignTop)
        layout.setSpacing(10)
        # What shows while keys are captured (hidden while keys are picked to be removed).
        self._capture_widgets: list[QWidget] = []

        self._instructions = QLabel(
            instructions
            or f"Press your wanted hotkey, key combination, mouse button or controller button for {area_name}, then let go to set it.",
            self,
        )
        self._instructions.setWordWrap(True)
        self._instructions.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # Focusable purely so a screen reader announces this text the moment the
        # dialog opens; the actual key capture is a global hook (HotkeyService)
        # and doesn't care what has keyboard focus.
        self._instructions.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        layout.addWidget(self._instructions)
        self._capture_widgets.append(self._instructions)

        # The keys pressed so far, drawn as key caps like the hotkey buttons everywhere else.
        self._keys = HotkeyButton(PLACEHOLDER_TEXT, self)
        self._keys.set_hotkey(None, PLACEHOLDER_TEXT)
        self._keys.setStyleSheet("QPushButton { border: none; background: transparent; }")  # Just the keys, no box.
        self._keys.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self._keys.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
        layout.addWidget(self._keys, 0, Qt.AlignmentFlag.AlignHCenter)
        self._capture_widgets.append(self._keys)

        cancel_note = QLabel("Press Esc to cancel", self)
        cancel_note.setAlignment(Qt.AlignmentFlag.AlignCenter)
        cancel_note.setStyleSheet("color: #777777;")
        layout.addWidget(cancel_note)
        self._capture_widgets.append(cancel_note)

        if can_unbind:
            self._buttons = QWidget(self)
            buttons = QHBoxLayout(self._buttons)
            buttons.setContentsMargins(0, 0, 0, 0)
            unbind_button = QPushButton("Unbind Hotkey", self._buttons)
            unbind_button.setAccessibleDescription("Take the hotkey away, so there is none")
            unbind_button.clicked.connect(self.unbind_requested)
            buttons.addWidget(unbind_button)
            self._add_button = QPushButton("Add Key", self._buttons)
            self._add_button.setAccessibleDescription("Add another key that does the same thing, keeping this one")
            self._add_button.clicked.connect(self._on_add_clicked)
            buttons.addWidget(self._add_button)
            if can_remove:
                remove_button = QPushButton("Remove a Key", self._buttons)
                remove_button.setAccessibleDescription("Pick which of the keys to take away, and keep the others")
                remove_button.clicked.connect(self._on_remove_clicked)
                buttons.addWidget(remove_button)
            layout.addWidget(self._buttons)
            self._capture_widgets.append(self._buttons)

    def _on_add_clicked(self) -> None:
        """Waiting for the extra key: the button shows ... until it comes."""
        self._add_button.setText(PLACEHOLDER_TEXT)
        self._add_button.setEnabled(False)
        self._instructions.setText("Press the extra key, then let go to add it.")
        self._instructions.setFocus(Qt.FocusReason.OtherFocusReason)
        self.add_requested.emit()

    def show_remove_view(self) -> None:
        """Opens straight on the keys to pick from (from the right-click menu's Remove a Key)."""
        self._on_remove_clicked()

    def _on_remove_clicked(self) -> None:
        """Shows every key of the hotkey, to click the ones to take away; Remove confirms."""
        self.remove_requested.emit()
        for widget in self._capture_widgets:
            widget.hide()
        intro = QLabel("Click the keys you don't want, then press Remove.", self)
        intro.setWordWrap(True)
        intro.setAlignment(Qt.AlignmentFlag.AlignCenter)
        intro.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self._layout.addWidget(intro)
        # One line for each hotkey, with the keys of a combination side by side on it: each key can be picked alone.
        self._key_buttons: list[list[tuple[str, QPushButton]]] = []
        for one in self._keys_now:
            line = []
            row = QHBoxLayout()
            row.setAlignment(Qt.AlignmentFlag.AlignCenter)
            for number, part in enumerate(split_hotkey(one)):
                if number:
                    row.addWidget(QLabel("+", self))
                button = HotkeyButton(format_hotkey(part), self)
                button.set_hotkey(part, format_hotkey(part))
                button.setCheckable(True)
                button.setStyleSheet(REMOVING_STYLE)
                button.setAccessibleName(f"Key {format_hotkey(part)}, press to take it away")
                button.toggled.connect(self._on_key_toggled)
                line.append((part, button))
                row.addWidget(button)
            self._key_buttons.append(line)
            self._layout.addLayout(row)
        self._change_button = QPushButton("Remove", self)
        self._change_button.setEnabled(False)
        self._change_button.setAccessibleDescription("Take away the keys picked above and keep the others")
        self._change_button.clicked.connect(self._on_change_clicked)
        self._layout.addWidget(self._change_button, 0, Qt.AlignmentFlag.AlignHCenter)
        self.setFixedHeight(120 + 44 * len(self._keys_now))
        intro.setFocus(Qt.FocusReason.OtherFocusReason)

    def _on_key_toggled(self) -> None:
        """Remove needs a key picked to go, and one left to keep (taking all away is Unbind Hotkey)."""
        every = [button for line in self._key_buttons for _part, button in line]
        picked = sum(1 for button in every if button.isChecked())
        self._change_button.setEnabled(0 < picked < len(every))

    def _on_change_clicked(self) -> None:
        """The hotkeys that are left: each without its picked keys (a hotkey with none left is gone)."""
        kept = []
        for line in self._key_buttons:
            parts = [part for part, button in line if not button.isChecked()]
            if parts:
                kept.append("+".join(parts))
        self.remove_confirmed.emit(kept)

    def set_progress(self, hotkey: str) -> None:
        """hotkey: the keys held so far, as the hotkey service writes them (empty: none yet)."""
        self._keys.set_hotkey(hotkey or None, PLACEHOLDER_TEXT)

    def showEvent(self, event) -> None:
        super().showEvent(event)
        self.activateWindow()
        self._instructions.setFocus(Qt.FocusReason.OtherFocusReason)

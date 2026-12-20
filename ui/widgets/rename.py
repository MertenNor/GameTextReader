"""Renaming a thing by its name: the name on a card that is renamed in place (InlineName), the header of a card with a
Rename button (CardHeader), and the windows that ask for a new name."""
from collections.abc import Callable

from PySide6.QtCore import QEvent, Qt
from PySide6.QtWidgets import QHBoxLayout, QInputDialog, QLabel, QLineEdit, QMessageBox, QPushButton, QWidget


def ask_copy_name(parent: QWidget, title: str, suggested: str, taken: set[str]) -> str | None:
    """Asks what to call a copy, with a name already filled in (which is fine to keep). Asks again until it is a name
    nothing else has. None if the user cancels."""
    text = suggested
    while True:
        text, accepted = QInputDialog.getText(parent, title, "Name of the copy:", QLineEdit.EchoMode.Normal, text)
        if not accepted:
            return None
        text = text.strip()
        if not text:
            text = suggested
            continue
        if text.casefold() in {name.casefold() for name in taken}:
            QMessageBox.information(parent, "Name in use", f'"{text}" is already the name of something else. Pick another.')
            continue
        return text


def ask_new_name(parent: QWidget, title: str, current: str, taken: set[str]) -> str | None:
    """Asks for a new name until it is one nothing else has. None if the user cancels or keeps the name."""
    text = current
    while True:
        text, accepted = QInputDialog.getText(parent, title, "New name:", QLineEdit.EchoMode.Normal, text)
        name = text.strip()
        if not accepted or not name or name == current:
            return None
        if name in taken:
            QMessageBox.information(parent, title, f'The name "{name}" is already used. Pick another.')
            text = name
            continue
        return name


class InlineName(QWidget):
    """The name on a card, renamed in place the same way as on a tile of the Read Areas list: double-click it,
    right-click it, or press F2 or Enter on it, type, then Enter (Esc keeps the old name).

    accept(new): whether the name may be used (it says why itself when it may not). on_renamed(new): called once it
    is the new name."""

    def __init__(
        self, text: str, accept: Callable[[str], bool], on_renamed: Callable[[str], None], parent: QWidget, font_size: int = 16
    ) -> None:
        super().__init__(parent)
        self._accept = accept
        self._on_renamed = on_renamed
        self._current = text
        self._editing = False
        row = QHBoxLayout(self)
        row.setContentsMargins(0, 0, 0, 0)
        self._label = QLabel(text, self)
        self._label.setStyleSheet(f"font-size: {font_size}px; font-weight: bold; border: none; background: transparent;")
        self._label.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        self._label.setContextMenuPolicy(Qt.ContextMenuPolicy.PreventContextMenu)
        self._label.installEventFilter(self)
        row.addWidget(self._label)
        self._edit = QLineEdit(text, self)
        self._edit.setStyleSheet(f"font-size: {font_size}px; font-weight: bold;")
        self._edit.setAccessibleName("Name")
        self._edit.editingFinished.connect(self._finish)
        self._edit.installEventFilter(self)
        self._edit.hide()
        row.addWidget(self._edit)
        self._describe()

    def text(self) -> str:
        return self._current

    def setText(self, text: str) -> None:
        self._current = text
        self._label.setText(text)
        self._describe()

    def _describe(self) -> None:
        self._label.setAccessibleName(f"Name: {self._current}")
        self._label.setAccessibleDescription("Double-click, right-click or press F2 to rename")

    def begin(self) -> None:
        if self._editing:
            return
        self._editing = True
        self._label.hide()
        self._edit.setText(self._current)
        self._edit.show()
        self._edit.setFocus(Qt.FocusReason.OtherFocusReason)
        self._edit.selectAll()

    def _finish(self, keep: bool = False) -> None:
        if not self._editing:
            return
        self._editing = False
        new = self._edit.text().strip()
        self._edit.hide()
        self._label.show()
        # Focus stays on the name, so it doesn't fall to the sidebar and change the tab.
        self._label.setFocus(Qt.FocusReason.OtherFocusReason)
        if keep or not new or new == self._current or not self._accept(new):
            return
        self.setText(new)
        self._on_renamed(new)

    def eventFilter(self, watched, event) -> bool:
        kind = event.type()
        if watched is self._label:
            if kind == QEvent.Type.MouseButtonDblClick or (
                kind == QEvent.Type.MouseButtonPress and event.button() == Qt.MouseButton.RightButton
            ):
                self.begin()
                return True
            if kind == QEvent.Type.KeyPress and event.key() in (Qt.Key.Key_F2, Qt.Key.Key_Return, Qt.Key.Key_Enter):
                self.begin()
                return True
        elif watched is self._edit and kind == QEvent.Type.KeyPress and event.key() == Qt.Key.Key_Escape:
            self._finish(keep=True)
            return True
        return super().eventFilter(watched, event)


class CardHeader(QWidget):
    """The top of a card on the right: its name, and a Rename button at the upper right. is_free(new) says whether a
    name can be used (and why not, to the user); on_renamed(new) is called once the name is changed."""

    def __init__(self, name: str, kind: str, is_free: Callable[[str], bool], on_renamed: Callable[[str], None], parent: QWidget) -> None:
        super().__init__(parent)
        self._name = name
        self._kind = kind
        self._is_free = is_free
        self._on_renamed = on_renamed
        row = QHBoxLayout(self)
        row.setContentsMargins(0, 0, 0, 0)
        self._title = QLabel(name, self)
        self._title.setStyleSheet("font-size: 16px; font-weight: bold; border: none; background: transparent;")
        row.addWidget(self._title)
        row.addStretch()
        self._button = QPushButton("Rename", self)
        self._button.setAccessibleName(f"Rename {name}")
        self._button.setAccessibleDescription(f"Type a new name for this {kind}")
        self._button.clicked.connect(self._ask)
        row.addWidget(self._button)

    def set_name(self, name: str) -> None:
        """The name was changed (here, or in the list)."""
        self._name = name
        self._title.setText(name)
        self._button.setAccessibleName(f"Rename {name}")

    def _ask(self) -> None:
        current = self._name
        while True:
            new = ask_new_name(self, f"Rename {self._kind.capitalize()}", current, set())
            if new is None:
                return
            if self._is_free(new):
                self.set_name(new)
                self._on_renamed(new)
                return
            current = new

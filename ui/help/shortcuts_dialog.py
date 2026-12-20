"""No Mouse? Use These Keys: the keys that work inside the program's window (moving around, lists), as key caps with their words for a screen
reader. The hotkeys a person sets for reading, stopping and so on are not here: those are in Settings, under Global Hotkeys, and
All Hotkeys shows every one of them."""
import html

from PySide6.QtCore import Qt
from PySide6.QtGui import QIcon
from PySide6.QtWidgets import QDialog, QHBoxLayout, QPushButton, QTextBrowser, QVBoxLayout, QWidget

from constants import APP_ICON_PATH
from ui.hotkeys.hotkey_button import format_hotkey

# (what the group is, [(the keys, what they do)]). The keys are written as hotkeys are, so they show in the person's own key names.
SHORTCUTS = (
    ("Moving around the window", (
        ("tab", "Go to the next control."),
        ("shift+tab", "Go to the previous control."),
        ("f6", "Go to the next area of the window: the tabs on the left, the page, and a panel that has slid in."),
        ("shift+f6", "Go to the previous area."),
        ("ctrl+tab", "Show the next tab."),
        ("ctrl+shift+tab", "Show the previous tab."),
        ("ctrl+page down", "Show the next tab (the same as Ctrl and Tab)."),
        ("ctrl+page up", "Show the previous tab."),
        ("esc", "Close a panel or an editor that is open."),
    )),
    ("In a list", (
        ("up", "Pick the layout or row above."),
        ("down", "Pick the one below."),
        ("enter", "Open the picked layout (in My Layouts). On a card in the Layout Browser: open its panel."),
        ("enter", "In the search box of My Layouts: open the first layout it found."),
        ("f2", "Rename the picked layout (in My Layouts)."),
        ("delete", "Delete the picked layout (in My Layouts). It asks first."),
        ("menu", "Show or hide the details of the picked layout (in My Layouts)."),
        ("shift+f10", "The same as the Menu key."),
    )),
)
NOTE = ("The hotkeys you set yourself, to read an area, stop reading and so on, are in Settings, under Global Hotkeys. Press All Hotkeys "
        "there to see every one. The File menu shows the keys of its own commands.")


def shortcuts_html(with_note: bool = True) -> str:
    """The list as rich text: each group with a title, each row with the keys as key caps (cells drawn like keys) and what they do. It is
    one text, so a screen reader reads it line by line with the arrow keys, and each row says "SKIFT + TAB" and then its words."""
    cap = ("border: 1px solid #9aa7b5; background-color: #ffffff; padding: 2px 7px; font-weight: bold; white-space: nowrap;")
    parts = []
    for title, rows in SHORTCUTS:
        parts.append(f'<h3 style="margin-top: 14px;">{html.escape(title)}</h3><table cellspacing="0" cellpadding="3">')
        for keys, what in rows:
            # One cell for the whole combination ("SKIFT + TAB"), so a screen reader reads it as one line and then the words.
            keys_cell = f'<table cellspacing="0" cellpadding="0"><tr><td style="{cap}">{html.escape(format_hotkey(keys))}</td></tr></table>'
            parts.append(f'<tr><td style="padding-right: 18px;">{keys_cell}</td><td>{html.escape(what)}</td></tr>')
        parts.append("</table>")
    if with_note:
        parts.append(f'<p style="margin-top: 16px; color: #555555;">{html.escape(NOTE)}</p>')
    return "".join(parts)


def build_shortcuts_list(parent: QWidget, with_note: bool = True) -> QTextBrowser:
    """The list in one reading area: one Tab stop, then the arrow keys read it line by line (the key caps are part of the text, so a
    screen reader says them too). Used by the window below and by the first-start window."""
    view = QTextBrowser(parent)
    view.setAccessibleName("Keys for moving around")
    view.setTextInteractionFlags(Qt.TextInteractionFlag.TextBrowserInteraction | Qt.TextInteractionFlag.TextSelectableByKeyboard)
    view.setStyleSheet("QTextBrowser { background-color: #ffffff; border: 1px solid #b9c7d6; border-radius: 8px; padding: 6px; }")
    view.setHtml(shortcuts_html(with_note))
    return view


class ShortcutsDialog(QDialog):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("No Mouse? Use These Keys")
        self.setWindowIcon(QIcon(APP_ICON_PATH))
        self.resize(640, 560)
        column = QVBoxLayout(self)
        column.setContentsMargins(20, 16, 20, 14)
        self._list = build_shortcuts_list(self)
        column.addWidget(self._list, 1)
        buttons = QHBoxLayout()
        buttons.addStretch()
        close = QPushButton("Close", self)
        close.setDefault(True)
        close.clicked.connect(self.accept)
        buttons.addWidget(close)
        column.addLayout(buttons)
        self._list.setFocus()  # The list to read first; Tab then goes to Close.

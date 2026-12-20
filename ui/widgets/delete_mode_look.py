"""How a tile looks while it is ticked for deleting (on the Automations and Read Areas tabs): its name and the line
under it get a line through them."""
from PySide6.QtWidgets import QLabel, QLineEdit, QWidget


def strike_tile(tile: QWidget, struck: bool) -> None:
    """Puts a line through the name and the grey line of the tile (or takes it away). The small labels ("Hotkey:",
    the match number, the Disabled tag) are left alone."""
    # The name on a Read Areas tile is a text box made to look like a label.
    for label in [*tile.findChildren(QLabel), *tile.findChildren(QLineEdit)]:
        text = label.text()
        if not text or text.endswith((":", "%")) or text == "Disabled":
            continue
        font = label.font()
        font.setStrikeOut(struck)
        label.setFont(font)

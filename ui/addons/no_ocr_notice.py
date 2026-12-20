"""The pop-up for a read that needs an OCR engine when none is selected."""
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent
from PySide6.QtWidgets import QApplication, QMessageBox

TITLE = "No OCR Engine Selected"
TEXT = (
    "There is no OCR engine to read the screen with.\n\n"
    "Open the Add-ons tab, pick an OCR engine and press Enable. "
    "Areas that read the clipboard or the selected text don't need one."
)

# Only one at a time, so a read that is tried again while it is open doesn't pile them up.
_open = False


def no_ocr_notice() -> None:
    """Tells the user a read can't happen without an OCR engine. Over the app's window that is in front, so it
    works for any caller, such as an area row that is not a widget."""
    global _open
    if _open:
        return
    _open = True
    try:
        window = QApplication.activeWindow()
        if window is not None:
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(window, TITLE))
        box = QMessageBox(QMessageBox.Icon.Information, TITLE, TEXT, QMessageBox.StandardButton.Ok, window)
        box.exec()
    finally:
        _open = False

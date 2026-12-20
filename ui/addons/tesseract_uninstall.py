"""Uninstalling Tesseract, which is a program installed on the computer by itself, not an add-on of this app: asks
first, and starts Tesseract's own uninstall program."""
from PySide6.QtWidgets import QMessageBox, QWidget

from services.ocr import tesseract_service


def can_uninstall() -> bool:
    """Whether Tesseract is found and has an uninstall program of its own."""
    exe = tesseract_service.find_exe()
    return bool(exe and tesseract_service.check(exe) and tesseract_service.uninstaller())


def ask_and_start(parent: QWidget) -> str | None:
    """Explains what will happen and asks; on yes, starts Tesseract's uninstall program. Returns the path of the
    Tesseract being removed (to watch for it being gone), or None when it was not started."""
    exe = tesseract_service.find_exe() or ""
    answer = QMessageBox.question(
        parent,
        "Uninstall Tesseract",
        f"Run Tesseract's own uninstall program?\n\n{exe}\n\nIt removes Tesseract from this computer, for every program "
        "that uses it. Windows may ask for permission first. Language files this app downloaded are kept.",
        QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        QMessageBox.StandardButton.No,
    )
    if answer != QMessageBox.StandardButton.Yes:
        return None
    try:
        return tesseract_service.start_uninstaller()
    except OSError as error:
        QMessageBox.warning(parent, "Uninstall Tesseract", f"Couldn't start the uninstall program: {error}")
        return None

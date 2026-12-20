"""The system clipboard as selected_text_service wants it: it can be saved whole and put back."""
from PySide6.QtCore import QMimeData
from PySide6.QtWidgets import QApplication


class ClipboardCopy:
    def save(self) -> QMimeData:
        """A copy of everything on the clipboard (text, pictures, files)."""
        copy = QMimeData()
        current = QApplication.clipboard().mimeData()
        if current is not None:
            for kind in current.formats():
                copy.setData(kind, current.data(kind))
        return copy

    def restore(self, saved: QMimeData) -> None:
        if saved.formats():
            QApplication.clipboard().setMimeData(saved)
        else:
            QApplication.clipboard().clear()

    def text(self) -> str:
        QApplication.processEvents()  # So a change made by another program is seen.
        return QApplication.clipboard().text()

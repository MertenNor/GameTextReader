"""Shown after loading a layout whose detection pictures weren't safe or
readable: lists them, each ticked for deletion, so a picture flagged by
mistake can be kept instead."""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QDialog,
    QDialogButtonBox,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QVBoxLayout,
    QWidget,
)


class RefusedPicturesDialog(QDialog):
    def __init__(self, pictures: list[tuple[str, str, str]], parent: QWidget | None = None) -> None:
        """pictures: (detection area name, why it was refused, the file
        it's in) for each."""
        super().__init__(parent)
        self.setWindowTitle("Unsafe Detection Areas Found")
        self.resize(620, 360)

        layout = QVBoxLayout(self)
        intro = QLabel(
            "These detection areas weren't safe or readable, so they weren't loaded. "
            "This happens when a layout file is damaged, or was made to cause trouble.\n\n"
            "Checked ones are deleted from the file. One can be flagged by mistake (for example a "
            "very large but normal one): uncheck it to keep it. A kept one stays in the "
            "file, but still isn't loaded.",
            self,
        )
        intro.setWordWrap(True)
        layout.addWidget(intro)

        self._list = QListWidget(self)
        self._list.setAccessibleName("Unsafe Detection Areas")
        for name, problem, where in pictures:
            item = QListWidgetItem(f"{name}: {problem} (in {where})")
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            item.setCheckState(Qt.CheckState.Checked)
            self._list.addItem(item)
        self._list.setCurrentRow(0)
        layout.addWidget(self._list, 1)

        note = QLabel(
            'The detection areas stay in your list; set each one again with '
            '"Set Detection Area" on the Automations tab.',
            self,
        )
        note.setWordWrap(True)
        layout.addWidget(note)

        buttons = QDialogButtonBox(self)
        delete_button = buttons.addButton("Delete Checked", QDialogButtonBox.ButtonRole.AcceptRole)
        keep_button = buttons.addButton("Keep All", QDialogButtonBox.ButtonRole.RejectRole)
        delete_button.setDefault(True)
        delete_button.clicked.connect(self.accept)
        keep_button.clicked.connect(self.reject)
        layout.addWidget(buttons)
        self._list.setFocus()

    def ticked(self) -> list[int]:
        """Indexes of the pictures to delete (none if Keep All was chosen,
        or the window was closed)."""
        if self.result() != QDialog.DialogCode.Accepted:
            return []
        return [i for i in range(self._list.count()) if self._list.item(i).checkState() == Qt.CheckState.Checked]

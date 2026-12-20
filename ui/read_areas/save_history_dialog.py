"""Save History: pick which of the scans to save, then save them in a text file."""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QCheckBox,
    QDialog,
    QHBoxLayout,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from services.automation.scan_history_service import ScanEntry

PREVIEW_CHARACTERS = 70


class SaveHistoryDialog(QDialog):
    def __init__(self, entries: list[ScanEntry], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Save History")
        self.resize(560, 420)
        self._entries = entries

        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("Check the scans to save:", self))
        self._list = QListWidget(self)
        self._list.setAccessibleName("Scans to save")
        for entry in entries:
            text = " ".join(entry.text.split()) or "No text was detected"
            if len(text) > PREVIEW_CHARACTERS:
                text = text[: PREVIEW_CHARACTERS - 3] + "..."
            item = QListWidgetItem(f"{entry.time:%H:%M:%S}  {entry.area_label}: {text}")
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            item.setCheckState(Qt.CheckState.Checked)
            self._list.addItem(item)
        layout.addWidget(self._list, 1)

        # What goes into the file for each scan, besides its text.
        include = QHBoxLayout()
        include.addWidget(QLabel("Include:", self))
        self._time_box = QCheckBox("Time", self)
        self._area_box = QCheckBox("Area Name", self)
        self._translation_box = QCheckBox("Translation (language and original text)", self)
        for box in (self._time_box, self._area_box, self._translation_box):
            box.setChecked(True)
            include.addWidget(box)
        include.addStretch()
        layout.addLayout(include)

        buttons = QHBoxLayout()
        all_button = QPushButton("Check All", self)
        all_button.clicked.connect(lambda: self._set_all(Qt.CheckState.Checked))
        buttons.addWidget(all_button)
        none_button = QPushButton("Uncheck All", self)
        none_button.clicked.connect(lambda: self._set_all(Qt.CheckState.Unchecked))
        buttons.addWidget(none_button)
        buttons.addStretch()
        self._save_button = QPushButton("Save...", self)
        self._save_button.setDefault(True)
        self._save_button.clicked.connect(self.accept)
        buttons.addWidget(self._save_button)
        cancel = QPushButton("Cancel", self)
        cancel.clicked.connect(self.reject)
        buttons.addWidget(cancel)
        layout.addLayout(buttons)
        self._list.itemChanged.connect(self._update_save_button)
        self._update_save_button()

    def _set_all(self, state: Qt.CheckState) -> None:
        for row in range(self._list.count()):
            self._list.item(row).setCheckState(state)

    def _update_save_button(self) -> None:
        self._save_button.setEnabled(bool(self.checked()))

    def include_options(self) -> dict[str, bool]:
        """What to put in the file besides the text (the arguments of scan_history_service.format_entries)."""
        return {
            "include_time": self._time_box.isChecked(),
            "include_area": self._area_box.isChecked(),
            "include_translation": self._translation_box.isChecked(),
        }

    def checked(self) -> list[ScanEntry]:
        """The scans checked, in the order they are listed."""
        return [
            entry
            for row, entry in enumerate(self._entries)
            if self._list.item(row).checkState() == Qt.CheckState.Checked
        ]

"""OCR Language Packs: a panel that slides in over the Settings page, listing
each OCR engine's languages with a Download / Delete button per row. The
panel only shows and asks; installing and removing happen in
services/ocr/ocr_language_packs.py."""
import threading

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from services.ocr import ocr_language_packs as packs_service
from services.ocr import ocr_service
from ui.constants import DANGER_BUTTON_STYLE, SECONDARY_TEXT_STYLE, TABLE_HEADER_STYLE
from ui.widgets.locked_notice import DisabledCover
from ui.widgets.sizes import format_size
from ui.widgets.slide_panel import SlidePanel

ROW_HEIGHT = 30
STATE_LABELS = {
    packs_service.BUILT_IN: "Built In",
    packs_service.INSTALLED: "Installed",
    packs_service.AVAILABLE: "Not Installed",
}
ENGINE_NOTES = {
    ocr_service.RAPID_OCR: "Downloaded from RapidOCR's own model files, about 8 to 15 MB each.",
    ocr_service.TESSERACT_OCR: (
        "Downloaded from Tesseract's own language files (the fast set), about 1 to 8 MB each, and kept in this app's "
        "folder. The ones that came with Tesseract can't be deleted here."
    ),
    ocr_service.WINDOWS_OCR: (
        "Installed through Windows. Each install or delete asks for administrator "
        "permission and can take a few minutes."
    ),
}
NAME, SIZE, STATUS, ACTION = range(4)
UNKNOWN_SIZE = "Unknown"
LOOKING_UP_SIZE = "Checking..."


def _format_size(size: int) -> str:
    return format_size(size)


class OcrLanguagePacksPanel(SlidePanel):
    # Packs were installed or removed (so language lists can update).
    packs_changed = Signal()
    _progress = Signal(float)
    _finished = Signal(str)
    # (engine, pack id, size in bytes or None), from the size look-up thread.
    _size_found = Signal(str, str, object)

    def __init__(self, parent: QWidget) -> None:
        super().__init__(parent, "packsPanel")
        # (engine, pack id, name, verb) while installing or removing.
        self._busy: tuple[str, str, str, str] | None = None
        self._progress.connect(self._on_progress)
        self._finished.connect(self._on_finished)
        self._size_found.connect(self._on_size_found)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(10)

        header = QHBoxLayout()
        title = QLabel("OCR Language Packs", self)
        title.setStyleSheet("font-size: 14px; font-weight: bold;")
        header.addWidget(title)
        header.addStretch()
        self._close_button = QPushButton("Close", self)
        self._close_button.setAccessibleDescription("Close OCR Language Packs")
        self._close_button.clicked.connect(self.slide_out)
        header.addWidget(self._close_button)
        layout.addLayout(header)

        engine_row = QHBoxLayout()
        engine_row.addWidget(QLabel("For:", self))
        self._engine_combo = QComboBox(self)
        self._engine_combo.setAccessibleName("Language Packs For")
        self._fill_engines()
        self._engine_combo.currentIndexChanged.connect(self.refresh)
        engine_row.addWidget(self._engine_combo)
        self.focus_widget = self._engine_combo
        engine_row.addStretch()
        layout.addLayout(engine_row)

        self._note = QLabel(self)
        self._note.setWordWrap(True)
        self._note.setStyleSheet(SECONDARY_TEXT_STYLE)
        layout.addWidget(self._note)

        self._table = QTableWidget(0, 4, self)
        self._table.setTabKeyNavigation(False)  # Tab leaves the table (the arrow keys move inside it); it does not walk every cell.
        self._table.setHorizontalHeaderLabels(["Language", "Size", "Status", ""])
        self._table.horizontalHeader().setStyleSheet(TABLE_HEADER_STYLE)
        self._table.horizontalHeader().setSectionResizeMode(NAME, QHeaderView.ResizeMode.Stretch)
        self._table.horizontalHeader().setSectionResizeMode(SIZE, QHeaderView.ResizeMode.ResizeToContents)
        self._table.horizontalHeader().setSectionResizeMode(STATUS, QHeaderView.ResizeMode.ResizeToContents)
        self._table.horizontalHeader().setSectionResizeMode(ACTION, QHeaderView.ResizeMode.ResizeToContents)
        self._table.verticalHeader().hide()
        self._table.verticalHeader().setDefaultSectionSize(ROW_HEIGHT)
        self._table.setWordWrap(False)
        self._table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self._table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self._table.setAccessibleName("OCR Language Packs")
        layout.addWidget(self._table, 1)

        bottom = QHBoxLayout()
        self._folder_button = QPushButton("Open Language Packs Folder", self)
        self._folder_button.setAccessibleDescription("Open the folder this engine's language packs are kept in")
        self._folder_button.clicked.connect(lambda: packs_service.open_folder(self.engine()))
        bottom.addWidget(self._folder_button)
        bottom.addStretch()
        layout.addLayout(bottom)

        self._status = QLabel("", self)
        self._status.setWordWrap(True)
        layout.addWidget(self._status)

        # Shown while installing or removing: the real percentage for
        # downloads, a moving "busy" bar when the progress isn't known
        # (Windows doesn't report it).
        self._progress_bar = QProgressBar(self)
        self._progress_bar.setAccessibleName("Language Pack Progress")
        self._progress_bar.hide()
        layout.addWidget(self._progress_bar)

    def engine(self) -> str:
        return self._engine_combo.currentData()

    def _fill_engines(self) -> None:
        """The engines that have language packs now (RapidOCR once it's installed)."""
        chosen = self._engine_combo.currentData()
        self._engine_combo.blockSignals(True)
        self._engine_combo.clear()
        for engine in packs_service.engines_with_packs():
            self._engine_combo.addItem(ocr_service.ENGINE_LABELS[engine], engine)
        index = self._engine_combo.findData(chosen)
        self._engine_combo.setCurrentIndex(max(index, 0) if self._engine_combo.count() else -1)
        self._engine_combo.blockSignals(False)

    def slide_in(self, engine: str | None = None) -> None:
        self._fill_engines()
        if engine is not None and self._engine_combo.findData(engine) >= 0:
            self._engine_combo.setCurrentIndex(self._engine_combo.findData(engine))
        self.refresh()
        super().slide_in()

    # -- the list -------------------------------------------------------------------

    def refresh(self) -> None:
        engine = self.engine()
        if engine is None:
            return
        self._note.setText(ENGINE_NOTES.get(engine, ""))
        self._folder_button.setVisible(packs_service.folder(engine) is not None)
        all_packs = packs_service.packs(engine)
        installed_count = sum(pack.state != packs_service.AVAILABLE for pack in all_packs)
        self._table.setRowCount(len(all_packs))
        to_look_up = []
        for row, pack in enumerate(all_packs):
            self._table.setItem(row, NAME, QTableWidgetItem(pack.name))
            size = packs_service.known_size(engine, pack)
            if size is not None:
                size_text = _format_size(size)
            elif engine == ocr_service.RAPID_OCR and pack.state == packs_service.AVAILABLE:
                size_text = LOOKING_UP_SIZE
                to_look_up.append(pack)
            else:
                size_text = UNKNOWN_SIZE
            size_item = QTableWidgetItem(size_text)
            size_item.setData(Qt.ItemDataRole.UserRole, pack.id)
            self._table.setItem(row, SIZE, size_item)
            status = STATE_LABELS[pack.state]
            if self._busy and self._busy[0] == engine and self._busy[1] == pack.id:
                status = f"{self._busy[3]}..."
            self._table.setItem(row, STATUS, QTableWidgetItem(status))
            self._table.setCellWidget(row, ACTION, self._action_button(engine, pack, installed_count))
        if to_look_up:
            threading.Thread(target=self._look_up_sizes, args=(engine, to_look_up), daemon=True).start()

    def _look_up_sizes(self, engine: str, to_look_up: list) -> None:
        for pack in to_look_up:
            self._size_found.emit(engine, pack.id, packs_service.look_up_size(engine, pack))

    def _on_size_found(self, engine: str, pack_id: str, size) -> None:
        if engine != self.engine():
            return  # The list shows another engine by now.
        for row in range(self._table.rowCount()):
            item = self._table.item(row, SIZE)
            if item is not None and item.data(Qt.ItemDataRole.UserRole) == pack_id:
                item.setText(_format_size(size) if size is not None else UNKNOWN_SIZE)

    def _action_button(self, engine: str, pack, installed_count: int) -> QWidget | None:
        if pack.state == packs_service.BUILT_IN:
            return None
        if pack.state == packs_service.INSTALLED:
            button = QPushButton("Delete", self._table)
            button.setStyleSheet(DANGER_BUTTON_STYLE)
            button.setAccessibleName(f"Delete {pack.name}")
            # Windows OCR needs at least one language to read anything.
            last_one = engine == ocr_service.WINDOWS_OCR and installed_count <= 1
            button.setEnabled(not last_one)
            DisabledCover(  # Kept alive by its parent; it says why a click does nothing while the button is greyed out.
                button,
                lambda: "Windows OCR needs at least one language to read anything, so the last one can't be deleted.",
                "Last Language",
            )
            button.clicked.connect(lambda: self._start(engine, pack.id, pack.name, install=False))
        else:
            label = "Install" if packs_service.needs_admin(engine) else "Download"
            button = QPushButton(label, self._table)
            button.setAccessibleName(f"{label} {pack.name}")
            button.clicked.connect(lambda: self._start(engine, pack.id, pack.name, install=True))
        if self._busy is not None:
            button.setEnabled(False)  # One at a time.
        return button

    # -- installing and removing ------------------------------------------------------

    def _start(self, engine: str, pack_id: str, name: str, install: bool) -> None:
        if packs_service.needs_admin(engine):
            what = "Installing" if install else "Deleting"
            done = "Installed" if install else "Not Installed"
            answer = QMessageBox.question(
                self,
                "OCR Language Packs",
                f"{what} {name} for {ocr_service.ENGINE_LABELS[engine]} is done by Windows itself. "
                "Here's what happens next:\n\n"
                "1. Windows asks \"Do you want to allow this app to make changes to your "
                "device?\" for Windows PowerShell. Choose Yes.\n"
                f"2. Windows {'downloads and installs' if install else 'removes'} {name} in the "
                "background. This can take a few minutes, and no other window opens.\n"
                f"3. When it's done, {name} shows as {done} in this list.\n\n"
                "Continue?",
            )
            if answer != QMessageBox.StandardButton.Yes:
                return
        elif not install:
            answer = QMessageBox.question(self, "OCR Language Packs", f"Delete {name}?\nYou can download it again later.")
            if answer != QMessageBox.StandardButton.Yes:
                return
        verb = ("Installing" if packs_service.needs_admin(engine) else "Downloading") if install else "Deleting"
        self._busy = (engine, pack_id, name, verb)
        self._show_status(f"{verb} {name}...")
        # Busy until the first real percentage arrives (if one ever does).
        self._progress_bar.setRange(0, 0)
        self._progress_bar.show()
        self.refresh()

        def work() -> None:
            try:
                if install:
                    packs_service.install(engine, pack_id, lambda fraction: self._progress.emit(fraction))
                else:
                    packs_service.remove(engine, pack_id)
            except Exception as error:  # noqa: BLE001 - shown to the user
                self._finished.emit(str(error) or type(error).__name__)
                return
            self._finished.emit("")

        threading.Thread(target=work, daemon=True).start()

    def _on_progress(self, fraction: float) -> None:
        if self._busy is None:
            return
        engine, pack_id, name, verb = self._busy
        percent = round(fraction * 100)
        if self._progress_bar.maximum() == 0:
            self._progress_bar.setRange(0, 100)
        self._progress_bar.setValue(percent)
        for row in range(self._table.rowCount()):
            if self._table.item(row, NAME).text() == name:
                self._table.item(row, STATUS).setText(f"{verb} {percent}%")
        self._status.setText(f"{verb} {name}... {percent}%")

    def _on_finished(self, error: str) -> None:
        engine, pack_id, name, verb = self._busy
        self._busy = None
        self._progress_bar.hide()
        if error:
            self._show_status(f"Couldn't finish with {name}: {error}")
        else:
            done = {"Downloading": "Downloaded", "Installing": "Installed"}.get(verb, "Deleted")
            self._show_status(f"{done} {name}.")
            self.packs_changed.emit()
        self.refresh()

    def _show_status(self, text: str) -> None:
        self._status.setText(text)
        QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, text))

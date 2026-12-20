"""Download Languages: a panel that slides in over the translation settings, listing the
language files of the translator in use with a Download / Delete button each. It only
shows and asks; downloading and removing happen in services/translation/translation_service.py."""
import threading

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from services.addons import addon_service
from services.translation import translation_service as translation
from services.translation.translation_pairs import LanguagePair
from ui.constants import DANGER_BUTTON_STYLE, SECONDARY_TEXT_STYLE, TABLE_HEADER_STYLE
from ui.widgets.sizes import format_size
from ui.widgets.slide_panel import SlidePanel

MIN_WIDTH = 560
ROW_HEIGHT = 30
NAME, SIZE, STATUS, ACTION = range(4)
ALL_LANGUAGES = "All Languages"


def _format_size(size: int) -> str:
    return format_size(size, 0)


class TranslationDownloadPanel(SlidePanel):
    # A language file was downloaded or deleted.
    files_changed = Signal()
    _progress = Signal(float)
    _finished = Signal(str)

    def __init__(self, parent: QWidget) -> None:
        super().__init__(parent, "translationDownloadPanel")
        # While downloading: (the language file, what is being done). Several files can
        # be asked for at once; they are done one after the other.
        self._busy: tuple[LanguagePair, str] | None = None
        self._queue: list[LanguagePair] = []
        self._cancel = threading.Event()
        self._action_buttons: dict[str, QPushButton] = {}
        self._progress.connect(self._on_progress)
        self._finished.connect(self._on_finished)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(10)

        header = QHBoxLayout()
        title = QLabel("Download Languages", self)
        title.setStyleSheet("font-size: 14px; font-weight: bold;")
        header.addWidget(title)
        header.addStretch()
        close_button = QPushButton("Close", self)
        close_button.setAccessibleDescription("Close Download Languages")
        close_button.clicked.connect(self.slide_out)
        header.addWidget(close_button)
        layout.addLayout(header)

        self._note = QLabel(self)
        self._note.setWordWrap(True)
        self._note.setStyleSheet(SECONDARY_TEXT_STYLE)
        layout.addWidget(self._note)

        filters = QHBoxLayout()
        filters.addWidget(QLabel("Language:", self))
        self._language_combo = QComboBox(self)
        self._language_combo.setAccessibleName("Language")
        self._language_combo.setMinimumWidth(200)
        self._language_combo.currentIndexChanged.connect(self._apply_filters)
        filters.addWidget(self._language_combo)
        self._search = QLineEdit(self)
        self._search.setPlaceholderText("Search languages")
        self._search.setAccessibleName("Search languages")
        self._search.setClearButtonEnabled(True)
        self._search.textChanged.connect(self._apply_filters)
        filters.addWidget(self._search, 1)
        layout.addLayout(filters)
        self.focus_widget = self._language_combo

        self._table = QTableWidget(0, 4, self)
        self._table.setTabKeyNavigation(False)  # Tab leaves the table (the arrow keys move inside it); it does not walk every cell.
        self._table.setHorizontalHeaderLabels(["Languages", "Size", "Status", ""])
        table_header = self._table.horizontalHeader()
        table_header.setStyleSheet(TABLE_HEADER_STYLE)
        table_header.setSectionResizeMode(NAME, QHeaderView.ResizeMode.Stretch)
        for column in (SIZE, STATUS, ACTION):
            table_header.setSectionResizeMode(column, QHeaderView.ResizeMode.ResizeToContents)
        self._table.verticalHeader().hide()
        self._table.verticalHeader().setDefaultSectionSize(ROW_HEIGHT)
        self._table.setWordWrap(False)
        self._table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self._table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self._table.setAccessibleName("Translation languages")
        layout.addWidget(self._table, 1)

        bottom = QHBoxLayout()
        folder_button = QPushButton("Open Languages Folder", self)
        folder_button.setAccessibleDescription("Open the folder the language files are kept in")
        folder_button.clicked.connect(translation.open_folder)
        bottom.addWidget(folder_button)
        self._cancel_button = QPushButton("Cancel Download", self)
        self._cancel_button.clicked.connect(self._cancel.set)
        self._cancel_button.hide()
        bottom.addWidget(self._cancel_button)
        bottom.addStretch()
        layout.addLayout(bottom)
        self._status = QLabel("", self)
        self._status.setWordWrap(True)
        layout.addWidget(self._status)
        self._progress_bar = QProgressBar(self)
        self._progress_bar.setAccessibleName("Download progress")
        self._progress_bar.hide()
        layout.addWidget(self._progress_bar)

        self._shown_engine: str | None = None

    def panel_width(self, page_width: int) -> int:
        return min(page_width, max(MIN_WIDTH, page_width // 2))

    def slide_in(self, pairs: list[LanguagePair] | None = None) -> None:
        """pairs: language files to start downloading as it opens."""
        self.refresh()
        super().slide_in()
        if pairs:
            self.start(pairs)

    def is_busy(self) -> bool:
        return self._busy is not None

    # -- the list -------------------------------------------------------------------------

    def refresh(self) -> None:
        """The list for the translator in use, with what is downloaded now."""
        engine = translation.engine()
        if engine != self._shown_engine:
            self._fill_rows(engine)
        for row, pair in enumerate(translation.pairs()):
            if self._busy and self._busy[0] is pair:
                status = f"{self._busy[1]}..."
            else:
                status = "Downloaded" if translation.is_downloaded(pair) else "Not Downloaded"
            self._table.item(row, STATUS).setText(status)
            self._update_action_button(pair)

    def _fill_rows(self, engine: str | None) -> None:
        self._shown_engine = engine
        self._note.setText(
            f"Language files for {translation.ENGINE_LABELS.get(engine, '')}. Each translates one language "
            "into another. Two languages with no file between them are translated through English, "
            "which needs both of their English files."
        )
        names = {}
        for pair in translation.pairs():
            names[pair.from_code] = pair.from_name
            names[pair.to_code] = pair.to_name
        chosen = self._language_combo.currentData()
        self._language_combo.blockSignals(True)
        self._language_combo.clear()
        self._language_combo.addItem(ALL_LANGUAGES, "")
        for code, name in sorted(names.items(), key=lambda item: item[1]):
            self._language_combo.addItem(name, code)
        self._language_combo.setCurrentIndex(max(self._language_combo.findData(chosen), 0))
        self._language_combo.blockSignals(False)
        pairs = translation.pairs()
        self._action_buttons.clear()
        self._table.setRowCount(0)
        self._table.setRowCount(len(pairs))
        for row, pair in enumerate(pairs):
            name_item = QTableWidgetItem(f"{pair.from_name} to {pair.to_name}")
            name_item.setData(Qt.ItemDataRole.UserRole, pair.code)
            self._table.setItem(row, NAME, name_item)
            self._table.setItem(row, SIZE, QTableWidgetItem(_format_size(pair.size)))
            self._table.setItem(row, STATUS, QTableWidgetItem(""))
            # Made once; refresh() changes what it says and does.
            button = QPushButton(self._table)
            button.clicked.connect(lambda _checked=False, pair=pair: self._on_action(pair))
            self._action_buttons[pair.code] = button
            self._table.setCellWidget(row, ACTION, button)
        self._apply_filters()

    def _apply_filters(self) -> None:
        language = self._language_combo.currentData()
        wanted = self._search.text().strip().lower()
        for row, pair in enumerate(translation.pairs()):
            shown = (not language or language in (pair.from_code, pair.to_code)) and (
                not wanted or wanted in self._table.item(row, NAME).text().lower()
            )
            self._table.setRowHidden(row, not shown)

    def _update_action_button(self, pair: LanguagePair) -> None:
        button = self._action_buttons.get(pair.code)
        if button is None:
            return
        label = "Delete" if translation.is_downloaded(pair) else "Download"
        button.setText(label)
        button.setStyleSheet(DANGER_BUTTON_STYLE if label == "Delete" else "")
        button.setAccessibleName(f"{label} {pair.from_name} to {pair.to_name}")
        button.setEnabled(self._busy is None)

    def _on_action(self, pair: LanguagePair) -> None:
        if translation.is_downloaded(pair):
            self._on_delete(pair)
        else:
            self.start([pair])

    # -- downloading and deleting -----------------------------------------------------------

    def start(self, pairs: list[LanguagePair]) -> None:
        if not pairs or self._busy is not None:
            return
        self._queue = list(pairs)
        self._next_download()

    def _next_download(self) -> None:
        pair = self._queue.pop(0)
        self._busy = (pair, "Downloading")
        self._cancel.clear()
        self._show_status(f"Downloading {pair.from_name} to {pair.to_name}...")
        self._progress_bar.setRange(0, 0)
        self._progress_bar.show()
        self._cancel_button.show()
        self.refresh()

        def work() -> None:
            try:
                translation.download(pair, lambda fraction: self._progress.emit(fraction), self._cancel.is_set)
            except addon_service.Cancelled:
                self._finished.emit("Cancelled")
                return
            except Exception as error:  # noqa: BLE001 - shown to the user
                self._finished.emit(str(error) or type(error).__name__)
                return
            self._finished.emit("")

        threading.Thread(target=work, daemon=True).start()

    def _on_progress(self, fraction: float) -> None:
        if self._busy is None:
            return
        pair = self._busy[0]
        if self._progress_bar.maximum() == 0:
            self._progress_bar.setRange(0, 100)
        percent = round(fraction * 100)
        self._progress_bar.setValue(percent)
        for row in range(self._table.rowCount()):
            if self._table.item(row, NAME).data(Qt.ItemDataRole.UserRole) == pair.code:
                self._table.item(row, STATUS).setText(f"Downloading {percent}%")
        self._status.setText(f"Downloading {pair.from_name} to {pair.to_name}... {percent}%")

    def _on_finished(self, error: str) -> None:
        pair = self._busy[0]
        self._busy = None
        self._progress_bar.hide()
        self._cancel_button.hide()
        if error:
            self._queue = []
            self._show_status(
                "Cancelled." if error == "Cancelled" else f"Couldn't download {pair.from_name} to {pair.to_name}: {error}"
            )
        else:
            self._show_status(f"Downloaded {pair.from_name} to {pair.to_name}.")
            self.files_changed.emit()
        if self._queue:
            self._next_download()
            return
        self.refresh()

    def _on_delete(self, pair: LanguagePair) -> None:
        answer = QMessageBox.question(
            self, "Download Languages", f"Delete {pair.from_name} to {pair.to_name}?\nYou can download it again later."
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        translation.remove(pair)
        self._show_status(f"Deleted {pair.from_name} to {pair.to_name}.")
        self.files_changed.emit()
        self.refresh()

    def _show_status(self, text: str) -> None:
        self._status.setText(text)
        QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, text))

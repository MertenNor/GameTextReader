"""The Debug Console (File > Debug Console): the app's recent log, and the last
image a read captured (as it was, or after image processing), for troubleshooting.
A plain window rather than a dialog on purpose, so it doesn't count as an open
settings window and hotkeys keep working while it watches reads."""
import time
from datetime import datetime

import logging_config
from constants import APP_DOCUMENTS_DIR
from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QColor, QSyntaxHighlighter, QTextCharFormat
from PySide6.QtWidgets import (
    QCheckBox,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSplitter,
    QVBoxLayout,
    QWidget,
)

from services.system import folders
from services.system.debug_log_service import debug_log
from ui import window_memory
from ui.constants import SECONDARY_TEXT_STYLE
from ui.widgets.zoom_image_view import ZoomImageView

WINDOW_SIZE = (690, 500)
# Lines shown; the full log is in the log file.
MAX_SHOWN_LINES = 250
REFRESH_MS = 200
NO_IMAGE_TEXT = "No image read yet in any area"


class _LogColors(QSyntaxHighlighter):
    """Warnings in orange and errors in red."""

    def __init__(self, document) -> None:
        super().__init__(document)
        self._warning = QTextCharFormat()
        self._warning.setForeground(QColor("#b36b00"))
        self._error = QTextCharFormat()
        self._error.setForeground(QColor("#c62828"))
        self._error.setFontWeight(700)

    def highlightBlock(self, text: str) -> None:
        if "[ERROR]" in text or "[CRITICAL]" in text:
            self.setFormat(0, len(text), self._error)
        elif "[WARNING]" in text:
            self.setFormat(0, len(text), self._warning)


class DebugWindow(QWidget):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent, Qt.WindowType.Window)
        self.setWindowTitle("Debug Console")
        self.resize(*WINDOW_SIZE)
        window_memory.remember(self, "debug_console")
        self._seen_lines = 0
        self._shown_image_version = -1
        self._sized = False

        layout = QVBoxLayout(self)
        layout.setContentsMargins(8, 8, 8, 8)

        controls = QHBoxLayout()
        picture_controls = QVBoxLayout()
        self._show_image_checkbox = QCheckBox("Show Last Captured Image", self)
        self._show_image_checkbox.setChecked(True)
        self._show_image_checkbox.setAccessibleDescription("Show the last image a read captured")
        self._show_image_checkbox.toggled.connect(lambda _checked: self._show_image())
        picture_controls.addWidget(self._show_image_checkbox)
        # Under it: the picture as OCR got it (with image processing), or as it was captured.
        self._processing_checkbox = QCheckBox("Show With Image Processing", self)
        self._processing_checkbox.setChecked(True)
        self._processing_checkbox.setAccessibleDescription(
            "Show the image after image processing, which is what OCR reads. Uncheck to see it as it was captured"
        )
        self._processing_checkbox.toggled.connect(lambda _checked: self._show_image())
        picture_controls.addWidget(self._processing_checkbox)
        controls.addLayout(picture_controls)
        controls.addSpacing(8)
        controls.addStretch()
        folder_button = QPushButton("Open Data Folder", self)
        folder_button.setAccessibleDescription("Open the folder with the log, layouts and settings")
        folder_button.clicked.connect(self._on_open_folder)
        controls.addWidget(folder_button)
        save_log_button = QPushButton("Save Log", self)
        save_log_button.clicked.connect(self._on_save_log)
        controls.addWidget(save_log_button)
        clear_button = QPushButton("Clear Console", self)
        clear_button.clicked.connect(self._on_clear)
        controls.addWidget(clear_button)
        save_image_button = QPushButton("Save Image", self)
        save_image_button.clicked.connect(self._on_save_image)
        controls.addWidget(save_image_button)
        layout.addLayout(controls)

        # Under the buttons: look for words in the log, and ask for the extra messages.
        log_controls = QHBoxLayout()
        self._search = QLineEdit(self)
        self._search.setPlaceholderText("Search the log")
        self._search.setClearButtonEnabled(True)
        self._search.setAccessibleName("Search the log")
        self._search.setAccessibleDescription("Show only the lines with these words in them")
        self._search.textChanged.connect(self._on_search_changed)
        log_controls.addWidget(self._search, 1)
        self._detailed_checkbox = QCheckBox("Detailed Log", self)
        self._detailed_checkbox.setAccessibleDescription(
            "Also log the small things: hotkeys registered, and errors that were ignored. Off by default"
        )
        self._detailed_checkbox.toggled.connect(logging_config.set_detailed)
        log_controls.addWidget(self._detailed_checkbox)
        layout.addLayout(log_controls)

        # Dragging the handle between the image and the log resizes them.
        splitter = QSplitter(Qt.Orientation.Vertical, self)
        splitter.setChildrenCollapsible(False)

        image_panel = self._image_panel = QWidget(splitter)
        image_layout = QVBoxLayout(image_panel)
        image_layout.setContentsMargins(0, 0, 0, 0)
        self._caption = QLabel("", image_panel)
        self._caption.setStyleSheet(SECONDARY_TEXT_STYLE)
        image_layout.addWidget(self._caption)
        self._viewer = ZoomImageView(image_panel)
        image_layout.addWidget(self._viewer, 1)
        splitter.addWidget(image_panel)

        self._log_view = QPlainTextEdit(splitter)
        self._log_view.setReadOnly(True)
        self._log_view.setMaximumBlockCount(MAX_SHOWN_LINES)
        self._log_view.setLineWrapMode(QPlainTextEdit.LineWrapMode.NoWrap)
        self._log_view.setAccessibleName("Log")
        self._colors = _LogColors(self._log_view.document())
        splitter.addWidget(self._log_view)
        splitter.setSizes([180, 260])
        layout.addWidget(splitter, 1)

        self._timer = QTimer(self)
        self._timer.timeout.connect(self._refresh)
        self._timer.start(REFRESH_MS)
        self._refresh()

    def showEvent(self, event) -> None:
        super().showEvent(event)
        if not self._sized:
            # Only now has the image area its real size, so only now can the scale that fits be picked.
            self._sized = True
            QTimer.singleShot(0, self._fit_picture)

    def _fit_picture(self) -> None:
        self._show_image(fit=True)

    # -- keeping up to date ------------------------------------------------------------

    def _matching(self, lines: list[str]) -> list[str]:
        """The lines with the searched words in them (all of them when nothing is searched)."""
        words = self._search.text().strip().lower()
        return [line for line in lines if words in line.lower()] if words else lines

    def _on_search_changed(self) -> None:
        self._log_view.setPlainText("\n".join(self._matching(debug_log.all_lines())[-MAX_SHOWN_LINES:]))
        self._scroll_log_to_end()

    def _refresh(self) -> None:
        lines, self._seen_lines, restart = debug_log.lines_since(self._seen_lines)
        lines = self._matching(lines)
        if restart:
            self._log_view.setPlainText("\n".join(lines[-MAX_SHOWN_LINES:]))
            self._scroll_log_to_end()
        elif lines:
            scrollbar = self._log_view.verticalScrollBar()
            at_end = scrollbar.value() >= scrollbar.maximum() - 2
            for line in lines:
                self._log_view.appendPlainText(line)
            # Only follow new lines when already at the end, so reading
            # further up isn't interrupted.
            if at_end:
                self._scroll_log_to_end()
        version = debug_log.last_image()[3]
        if version != self._shown_image_version:
            self._shown_image_version = version
            self._show_image(fit=True)

    def _scroll_log_to_end(self) -> None:
        scrollbar = self._log_view.verticalScrollBar()
        scrollbar.setValue(scrollbar.maximum())

    def _shown_picture(self):
        """The image the checkboxes ask for, and whether it's the processed one."""
        processed = debug_log.last_image()[0]
        original = debug_log.last_original()
        # The same picture when no image processing was done: nothing to switch between.
        changed = processed is not None and original is not None and original is not processed
        self._processing_checkbox.setEnabled(changed)
        if not changed:
            return processed, False
        if self._processing_checkbox.isChecked():
            return processed, True
        return original, False

    def _show_image(self, fit: bool = False) -> None:
        """fit: a new picture, shown as large as fits (up to 100%) instead of at the zoom in use."""
        _, source, when, _ = debug_log.last_image()
        image, processed = self._shown_picture()
        # Unticked: the picture's place goes to the log.
        self._image_panel.setVisible(self._show_image_checkbox.isChecked())
        if not self._show_image_checkbox.isChecked():
            return
        if image is None:
            self._viewer.set_message(NO_IMAGE_TEXT)
            self._caption.setText("")
            return
        self._viewer.set_image(image, fit)
        kind = "after image processing" if processed else "as captured"
        caption = (
            f"{source or 'A read'}, {time.strftime('%H:%M:%S', time.localtime(when))}, "
            f"{image.width} by {image.height} pixels, {kind}"
        )
        self._caption.setText(caption)
        self._viewer.label.setAccessibleName(f"Last captured image: {caption}")

    # -- buttons --------------------------------------------------------------------------

    def _on_save_log(self) -> None:
        path, _ = QFileDialog.getSaveFileName(
            self, "Save Log", f"Log_{datetime.now():%Y-%m-%d_%H-%M-%S}.txt", "Text files (*.txt)"
        )
        if not path:
            return
        try:
            with open(path, "w", encoding="utf-8") as handle:
                handle.write(debug_log.all_text())
        except OSError as error:
            QMessageBox.critical(self, "Save Log", f"Couldn't save the log:\n{error}")

    def _on_open_folder(self) -> None:
        folders.open_folder(APP_DOCUMENTS_DIR)

    def _on_clear(self) -> None:
        debug_log.clear()
        self._seen_lines = 0
        self._log_view.clear()

    def _on_save_image(self) -> None:
        source = debug_log.last_image()[1]
        image, _ = self._shown_picture()  # What's shown is what's saved.
        if image is None:
            QMessageBox.information(self, "Save Image", "No image has been read yet.")
            return
        name = (source or "Image").replace(" ", "_")
        path, _ = QFileDialog.getSaveFileName(
            self, "Save Image", f"{name}_{datetime.now():%Y-%m-%d_%H-%M-%S}.png", "PNG files (*.png)"
        )
        if not path:
            return
        try:
            image.save(path, "PNG")
        except OSError as error:
            QMessageBox.critical(self, "Save Image", f"Couldn't save the image:\n{error}")

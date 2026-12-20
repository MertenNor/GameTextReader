"""The settings of one OCR engine, as a section of its panel on the Add-ons page: whether it reads every
area, its language, and (for RapidOCR) leaving out text it isn't sure about. The section only shows and
asks; the choices are kept by services/ocr/ocr_preferences.py."""
from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QFrame,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from services.ocr import ocr_language_packs as packs_service
from services.ocr import ocr_service, tesseract_service
from services.ocr.ocr_preferences import OcrPreferences, online_note_text
from ui.constants import SECONDARY_TEXT_STYLE, WARNING_TEXT_STYLE
from ui.widgets.enable_toggle import EnableToggle
from ui.widgets.no_wheel import ignore_wheel_unless_focused

AUTO_DETECT_TEXT = "Auto Detect"

# Lines an explanation up with its tick box's text.
EXPLANATION_INDENT = 22


class OcrEngineSettings(QWidget):
    # Its "OCR Language Packs..." button was pressed: the engine.
    packs_requested = Signal(str)

    def __init__(self, parent: QWidget, prefs: OcrPreferences, engine: str) -> None:
        super().__init__(parent)
        self._prefs = prefs
        self._engine = engine
        self._showing = False
        online = ocr_service.is_online(engine)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(6)

        heading = QHBoxLayout()
        title = QLabel("Settings", self)
        title.setStyleSheet("font-weight: bold; font-size: 14px;")
        heading.addWidget(title)
        line = QFrame(self)
        line.setFrameShape(QFrame.Shape.HLine)
        line.setStyleSheet("color: #b9c7d6;")
        heading.addWidget(line, 1)
        layout.addLayout(heading)

        label = ocr_service.ENGINE_LABELS[engine]
        self._toggle = EnableToggle(label, self)
        self._toggle.enable_requested.connect(self._on_enable)
        self._toggle.disable_requested.connect(self._on_disable)
        layout.addWidget(self._toggle)
        use_note = QLabel(
            "Enable makes this the default OCR engine. Read areas use the default, unless an area has an engine "
            "of its own (in its Settings). Disable leaves no default engine.",
            self,
        )
        use_note.setWordWrap(True)
        use_note.setStyleSheet(SECONDARY_TEXT_STYLE)
        layout.addWidget(use_note)

        self._language_combo: QComboBox | None = None
        self._packs_button: QPushButton | None = None
        if online:
            # An online engine finds the language itself, and can be told it to read better (when it takes a hint).
            row = QHBoxLayout()
            row.addWidget(QLabel("Language:", self))
            if ocr_service.languages(engine):
                self._language_combo = QComboBox(self)
                self._language_combo.setMinimumWidth(200)
                self._language_combo.setAccessibleName(f"{label} language")
                self._language_combo.setAccessibleDescription(
                    "Auto Detect lets the service find the language. Picking the language the text is written in can read it better"
                )
                ignore_wheel_unless_focused(self._language_combo)
                self._language_combo.currentIndexChanged.connect(self._on_language_changed)
                row.addWidget(self._language_combo)
            else:
                auto_combo = QComboBox(self)
                auto_combo.addItem(AUTO_DETECT_TEXT)
                auto_combo.setEnabled(False)
                auto_combo.setMinimumWidth(200)
                auto_combo.setAccessibleName(f"{label} language")
                auto_combo.setAccessibleDescription("This engine finds the language by itself, so there is nothing to pick")
                row.addWidget(auto_combo)
            row.addStretch()
            layout.addLayout(row)
            note = QLabel(online_note_text(engine), self)
            note.setWordWrap(True)
            note.setStyleSheet(WARNING_TEXT_STYLE)
            layout.addWidget(note)
        else:
            row = QHBoxLayout()
            language_label = QLabel("Language:", self)
            row.addWidget(language_label)
            self._language_combo = QComboBox(self)
            self._language_combo.setMinimumWidth(200)
            self._language_combo.setAccessibleName(f"{label} language")
            ignore_wheel_unless_focused(self._language_combo)
            self._language_combo.currentIndexChanged.connect(self._on_language_changed)
            row.addWidget(self._language_combo)
            self._packs_button = QPushButton("OCR Language Packs...", self)
            self._packs_button.setAccessibleDescription("Download or delete languages for this OCR engine")
            self._packs_button.clicked.connect(lambda: self.packs_requested.emit(self._engine))
            row.addWidget(self._packs_button)
            row.addStretch()
            layout.addLayout(row)
            has_packs = engine in packs_service.engines_with_packs()
            language_note = QLabel(
                "Lists the installed language packs. Get more with OCR Language Packs."
                if has_packs
                else "Lists the languages Tesseract has files for (its tessdata folder). To add one, put its .traineddata file there.",
                self,
            )
            language_note.setWordWrap(True)
            language_note.setStyleSheet(SECONDARY_TEXT_STYLE)
            layout.addWidget(language_note)

        self._mode_combo: QComboBox | None = None
        self._mode_note: QLabel | None = None
        if engine == ocr_service.TESSERACT_OCR:
            self._add_page_layout(layout)

        self._skip_box: QCheckBox | None = None
        self._confidence_label: QLabel | None = None
        self._confidence_spinbox: QSpinBox | None = None
        if engine in ocr_service.ENGINES_WITH_CONFIDENCE:
            explanation = (
                "Leaves out text the OCR isn't sure about, which is often garbage. "
                f"<b>Default:</b> off, with a minimum confidence of {ocr_service.MIN_CONFIDENCE_DEFAULT}%."
            )
            unsure_row = QHBoxLayout()
            self._skip_box = QCheckBox("Skip Unsure Text", self)
            self._skip_box.setAccessibleDescription(explanation.replace("<b>", "").replace("</b>", ""))
            self._skip_box.toggled.connect(self._on_skip_toggled)
            unsure_row.addWidget(self._skip_box)
            unsure_row.addSpacing(16)
            self._confidence_label = QLabel("Minimum Confidence:", self)
            unsure_row.addWidget(self._confidence_label)
            self._confidence_spinbox = QSpinBox(self)
            self._confidence_spinbox.setRange(1, 100)
            self._confidence_spinbox.setSuffix("%")
            self._confidence_spinbox.setAccessibleName("Minimum Confidence")
            self._confidence_spinbox.setAccessibleDescription(
                "How sure the OCR must be about a piece of text to read it. Higher leaves out more."
            )
            ignore_wheel_unless_focused(self._confidence_spinbox)
            self._confidence_spinbox.valueChanged.connect(self._on_confidence_changed)
            unsure_row.addWidget(self._confidence_spinbox)
            unsure_row.addStretch()
            layout.addLayout(unsure_row)
            unsure_note = QLabel(explanation, self)
            unsure_note.setTextFormat(Qt.TextFormat.RichText)
            unsure_note.setWordWrap(True)
            unsure_note.setStyleSheet(SECONDARY_TEXT_STYLE)
            unsure_note.setContentsMargins(EXPLANATION_INDENT, 0, 0, 0)
            layout.addWidget(unsure_note)

        prefs.subscribe_view(self.refresh)
        self.refresh()

    def _add_page_layout(self, layout: QVBoxLayout) -> None:
        """Tesseract's page segmentation mode: how it looks at the picture to find the text."""
        row = QHBoxLayout()
        row.addWidget(QLabel("Page Layout (PSM):", self))
        self._mode_combo = QComboBox(self)
        self._mode_combo.setAccessibleName("Page Layout (PSM)")
        self._mode_combo.setAccessibleDescription("How Tesseract analyzes and splits up the picture to find the text")
        for number, name, text in tesseract_service.PAGE_MODES:
            self._mode_combo.addItem(f"{number} ({name})", number)
            self._mode_combo.setItemData(self._mode_combo.count() - 1, text, Qt.ItemDataRole.ToolTipRole)
        ignore_wheel_unless_focused(self._mode_combo)
        self._mode_combo.currentIndexChanged.connect(self._on_mode_changed)
        row.addWidget(self._mode_combo)
        row.addStretch()
        layout.addLayout(row)
        intro = QLabel(
            "PSM (Page Segmentation Mode) controls how Tesseract analyzes and segments the image for text "
            "recognition. Different modes work better for different text layouts. Try other modes if the default "
            f"doesn't recognize your text accurately. <b>Default:</b> {tesseract_service.DEFAULT_PAGE_MODE}.",
            self,
        )
        intro.setTextFormat(Qt.TextFormat.RichText)
        intro.setWordWrap(True)
        intro.setStyleSheet(SECONDARY_TEXT_STYLE)
        layout.addWidget(intro)
        # What the chosen mode is for.
        self._mode_note = QLabel(self)
        self._mode_note.setWordWrap(True)
        layout.addWidget(self._mode_note)

    def _on_mode_changed(self, index: int) -> None:
        if self._showing or index < 0:
            return
        self._prefs.set_tesseract_page_mode(self._mode_combo.itemData(index))
        self._mode_note.setText(tesseract_service.PAGE_MODES[index][2])

    # -- showing what is chosen ----------------------------------------------------------------

    def refresh(self) -> None:
        """Shows the choices as they are now. The whole section is hidden while the engine can't be used."""
        self._showing = True
        try:
            self.setVisible(self._engine in ocr_service.available_engines())
            is_default = self._prefs.engine == self._engine
            used_in = [] if is_default else self._prefs.areas_using(self._engine)
            if used_in:
                names = ", ".join(used_in)
                note = f"Used in {names}" if len(used_in) == 1 else f"Used in {len(used_in)} areas: {names}"
            else:
                note = ""
            self._toggle.show_state(is_default, note)
            if self._language_combo is not None:
                self._fill_languages()
            if self._mode_combo is not None:
                index = max(self._mode_combo.findData(tesseract_service.page_mode()), 0)
                self._mode_combo.setCurrentIndex(index)
                self._mode_note.setText(tesseract_service.PAGE_MODES[index][2])
            if self._skip_box is not None:
                self._skip_box.setChecked(self._prefs.skip_unsure)
                self._confidence_spinbox.setValue(self._prefs.min_confidence_value)
                self._confidence_label.setEnabled(self._prefs.skip_unsure)
                self._confidence_spinbox.setEnabled(self._prefs.skip_unsure)
        finally:
            self._showing = False

    def _fill_languages(self) -> None:
        combo = self._language_combo
        combo.blockSignals(True)
        combo.clear()
        if ocr_service.is_online(self._engine):
            combo.addItem(AUTO_DETECT_TEXT, None)
        for language_id, name in ocr_service.languages(self._engine):
            combo.addItem(name, language_id)
        index = combo.findData(self._prefs.language_for(self._engine))
        if index < 0 and self._prefs.language_for(self._engine) is not None:
            # Its language pack was deleted: back to the engine's default.
            self._prefs.forget_language(self._engine)
        combo.setCurrentIndex(max(0, index))
        combo.blockSignals(False)
        if self._packs_button is not None:
            self._packs_button.setVisible(self._engine in packs_service.engines_with_packs())

    def toggle_button(self) -> QWidget:
        return self._toggle.focus_button()

    def focus_packs_button(self) -> None:
        if self._packs_button is not None:
            self._packs_button.setFocus()

    # -- changes ------------------------------------------------------------------------------

    def _on_enable(self) -> None:
        if self._prefs.engine != self._engine:
            self._prefs.choose_engine(self._engine)
            if ocr_service.is_online(self._engine):
                self._tell_language_is_automatic()
        self.refresh()

    def _on_disable(self) -> None:
        # Disabling the default engine leaves none: reads then say an OCR engine is needed.
        if self._prefs.engine == self._engine:
            self._prefs.disable_engine()
            text = f"{ocr_service.ENGINE_LABELS.get(self._engine, self._engine)} is disabled. No OCR engine is selected."
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, text))
        self.refresh()

    def _tell_language_is_automatic(self) -> None:
        """An online engine was made the default: its language is Auto Detect. Said out loud every time, and
        in a message the first time."""
        label = ocr_service.ENGINE_LABELS.get(self._engine, self._engine)
        text = f"{label} finds the language by itself, so the OCR language is Auto Detect."
        if ocr_service.languages(self._engine):
            text += " You can pick the language the text is written in, to read it better."
        QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, text))
        if not self._prefs.online_notice_seen:
            self._prefs.mark_online_notice_seen()
            QMessageBox.information(
                self,
                "OCR Language",
                text + "\nChoosing a local engine again brings its language list back.",
            )

    def _on_language_changed(self, index: int) -> None:
        if self._showing or index < 0:
            return
        language = self._language_combo.itemData(index)
        if language is None:
            self._prefs.forget_language(self._engine)  # Auto Detect (an online engine).
        else:
            self._prefs.set_language(self._engine, language)

    def _on_skip_toggled(self, checked: bool) -> None:
        if not self._showing:
            self._prefs.set_skip_unsure(checked)

    def _on_confidence_changed(self, value: int) -> None:
        if not self._showing:
            self._prefs.set_min_confidence(value)

"""The translation settings: which translator and languages are used. They are shown inside the panel of the
translator in use, in Add-ons (see AddonsPage.set_translation_page). The language files are downloaded in the
Download Languages panel that slides in over it. It only shows and asks; translating, downloading and removing
happen in services/translation/translation_service.py."""
from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from services.translation import ai_translators
from services.translation import translation_service as translation
from services.system.app_settings_service import AppSettings
from ui.constants import SECONDARY_TEXT_STYLE
from ui.widgets.separators import build_section_header
from ui.widgets.sizes import format_size
from ui.widgets.step_slider import StepSlider
from ui.addons.translation_download_panel import TranslationDownloadPanel

NONE_YET_TEXT = "No languages downloaded yet"
DEVICES = [("Processor (CPU) (default)", "cpu"), ("Graphics card", "auto")]
PRECISIONS = [("Automatic (default)", "auto"), ("Faster", "int8"), ("Standard", "float32")]
BEAM_RANGE = (1, 8)


class TranslationPage(QWidget):
    # Something here changed that is saved with the app's settings.
    changed = Signal()

    def __init__(self, panel_parent: QWidget, parent: QWidget | None = None) -> None:
        """panel_parent: the page the Download Languages panel slides in over (this page sits in a small panel)."""
        super().__init__(parent)
        self._applying = False
        # Looks at a language about to be translated from, against the OCR language: language code -> False when the
        # user cancelled. Set by the main window.
        self.source_check = None

        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 16, 20, 16)
        layout.setSpacing(8)

        layout.addWidget(build_section_header("Settings", self))
        layout.addWidget(
            self._grey_note(
                "Note: translators are better at some languages than others. If a translation looks wrong, "
                "try another translator for the same languages."
            )
        )
        # Only for a translator that works over the internet.
        self._online_note = self._grey_note("Sends the text you scan to Google.")
        layout.addWidget(self._online_note)
        # Only for an AI translator: what the text is, so it can choose the right words.
        self._hint_row = QWidget(self)
        hint_layout = QHBoxLayout(self._hint_row)
        hint_layout.setContentsMargins(0, 0, 0, 0)
        hint_layout.addWidget(QLabel("What is this text? (optional)", self._hint_row))
        self._hint_edit = QLineEdit(self._hint_row)
        self._hint_edit.setAccessibleName("What is this text")
        self._hint_edit.setAccessibleDescription(
            "Tell the AI what the text is, for example a game menu, so it picks the right words for single words"
        )
        self._hint_edit.setPlaceholderText("for example: a game menu")
        self._hint_edit.editingFinished.connect(self._on_hint_changed)
        hint_layout.addWidget(self._hint_edit, 1)
        layout.addWidget(self._hint_row)

        # Which model an AI translator uses: a list to pick from, and any other name can be typed.
        self._model_row = QWidget(self)
        model_layout = QHBoxLayout(self._model_row)
        model_layout.setContentsMargins(0, 0, 0, 0)
        model_layout.addWidget(QLabel("Model:", self._model_row))
        self._model_combo = QComboBox(self._model_row)
        self._model_combo.setEditable(True)
        self._model_combo.setMinimumWidth(240)
        self._model_combo.setAccessibleName("Model")
        self._model_combo.setAccessibleDescription(
            "The AI model that translates. Pick one from the list or type another model's name. A stronger model "
            "translates better and costs more"
        )
        self._model_combo.lineEdit().editingFinished.connect(self._on_model_changed)
        self._model_combo.activated.connect(lambda _index: self._on_model_changed())
        model_layout.addWidget(self._model_combo)
        model_layout.addStretch()
        layout.addWidget(self._model_row)

        # Enabling the translator is what turns translation on; Read Areas then has a Translate box for each area.
        # This is about the OCR language, which has to fit the language the text is in.
        self.ocr_follows_translation = True
        self._follow_checkbox = QCheckBox("Change the OCR Language to Match the Translation Language", self)
        self._follow_checkbox.setChecked(True)
        explanation = (
            "When you pick the language to translate from, the OCR language is changed to fit it if you have it. "
            "If you don't have that OCR language, you are told. Off: you are asked before it changes."
        )
        self._follow_checkbox.setAccessibleDescription(explanation)
        self._follow_checkbox.toggled.connect(self._on_follow_toggled)
        layout.addWidget(self._follow_checkbox)
        layout.addWidget(self._grey_note(explanation))

        languages_row = QHBoxLayout()
        languages_row.addWidget(QLabel("Translate scanned text from:", self))
        self._from_combo = self._language_combo("Translate scanned text from")
        self._from_combo.currentIndexChanged.connect(self._on_from_changed)
        languages_row.addWidget(self._from_combo)
        languages_row.addSpacing(12)
        languages_row.addWidget(QLabel("to:", self))
        self._to_combo = self._language_combo("Translate scanned text to")
        self._to_combo.currentIndexChanged.connect(self._on_changed)
        languages_row.addWidget(self._to_combo)
        languages_row.addStretch()
        layout.addLayout(languages_row)

        self._ready = QLabel(self)
        self._ready.setWordWrap(True)
        layout.addWidget(self._ready)

        buttons = QHBoxLayout()
        self._download_button = QPushButton("Download Languages...", self)
        self._download_button.setAccessibleDescription("Download the languages to translate, or delete the ones you have")
        self._download_button.clicked.connect(lambda: self._panel.slide_in())
        buttons.addWidget(self._download_button)
        self._get_missing_button = QPushButton("Download What's Needed", self)
        self._get_missing_button.setAccessibleDescription("Download the language files these two languages need")
        self._get_missing_button.clicked.connect(self._on_get_missing)
        buttons.addWidget(self._get_missing_button)
        buttons.addStretch()
        layout.addLayout(buttons)

        self._speed_box = QWidget(self)
        speed = QVBoxLayout(self._speed_box)
        speed.setContentsMargins(0, 0, 0, 0)
        speed.setSpacing(8)
        speed.addWidget(build_section_header("Speed and Quality", self))
        self._device_combo = self._speed_combo(
            speed,
            "Run on:",
            DEVICES,
            "Processor works on every computer. Graphics card is used when the computer has one, and is not "
            "used otherwise.",
        )
        self._precision_combo = self._speed_combo(
            speed,
            "Precision:",
            PRECISIONS,
            "Automatic picks what suits this computer. Faster is quicker with a little less accuracy. "
            "Standard is the most accurate.",
        )
        beam_row = QHBoxLayout()
        beam_row.addWidget(QLabel("Quality:", self))
        self._beam_slider = StepSlider(BEAM_RANGE[0], BEAM_RANGE[1], 1, 1, self, "", "Quality")
        self._beam_slider.value_changed.connect(self._on_speed_changed)
        beam_row.addWidget(self._beam_slider, 1)
        speed.addLayout(beam_row)
        speed.addWidget(self._grey_note("1 is faster. 8 gives better translations and takes longer. Default is 4."))
        layout.addWidget(self._speed_box)
        layout.addStretch()

        self._panel = TranslationDownloadPanel(panel_parent)
        self._panel.files_changed.connect(self._on_files_changed)
        self._panel.closed.connect(lambda: self._download_button.setFocus())

        self._fill_from()
        self._fill_to()
        self.refresh()
        self._show_engine_kind()

    def _show_engine_kind(self) -> None:
        """What only fits a translator that runs on this computer (language files, speed) is
        hidden for one that works over the internet."""
        online = translation.is_online()
        self._online_note.setVisible(online)
        if online:
            self._online_note.setText(f"Sends the text you scan to {self._service_name()}.")
        # A translator with one model or service for every pair has no language files to download, and
        # an online one has no model to speed up.
        self._download_button.setVisible(translation.needs_language_files())
        self._speed_box.setVisible(translation.uses_speed_settings())
        self._hint_row.setVisible(translation.is_ai())
        self._show_model()
        if translation.engine() == translation.ENGINE_OLLAMA:
            self._online_note.setVisible(True)
            self._online_note.setText("Sends the text you scan to the Ollama program on this computer.")

    def _service_name(self) -> str:
        """The online service in use, in words: Google, DeepL, Microsoft and so on."""
        return {
            "google": "Google", "deepl": "DeepL", "microsoft": "Microsoft",
            "openai": "OpenAI", "gemini": "Google (Gemini)", "claude": "Anthropic (Claude)",
        }.get(translation.engine() or "", "the service")

    def _show_model(self) -> None:
        """The model box: for the AI translators that have a choice of models (Ollama's model is set up in Add-ons)."""
        engine = translation.engine()
        has_choice = engine in ai_translators.MODEL_CHOICES
        self._model_row.setVisible(has_choice)
        if not has_choice:
            return
        self._model_combo.blockSignals(True)
        self._model_combo.clear()
        self._model_combo.addItems(ai_translators.MODEL_CHOICES[engine])
        self._model_combo.setCurrentText(ai_translators.model_for(engine))
        self._model_combo.blockSignals(False)

    def _on_model_changed(self) -> None:
        engine = translation.engine()
        if self._applying or engine not in ai_translators.MODEL_CHOICES:
            return
        ai_translators.set_model(engine, self._model_combo.currentText())
        self._model_combo.setCurrentText(ai_translators.model_for(engine))
        self.changed.emit()

    def _on_hint_changed(self) -> None:
        if not self._applying:
            translation.settings.hint = self._hint_edit.text().strip()
            self.changed.emit()

    def _grey_note(self, text: str) -> QLabel:
        note = QLabel(text, self)
        note.setWordWrap(True)
        note.setStyleSheet(SECONDARY_TEXT_STYLE)
        return note

    def _speed_combo(self, layout: QVBoxLayout, label: str, options: list[tuple[str, str]], note: str) -> QComboBox:
        row = QHBoxLayout()
        row.addWidget(QLabel(label, self))
        combo = QComboBox(self)
        combo.setAccessibleName(label.rstrip(":"))
        bold = QFont(combo.font())
        bold.setBold(True)
        for text, value in options:
            combo.addItem(text, value)
            if "(default)" in text:
                # The default choice is shown in bold in the list.
                combo.setItemData(combo.count() - 1, bold, Qt.ItemDataRole.FontRole)
        combo.currentIndexChanged.connect(self._on_speed_changed)
        row.addWidget(combo)
        row.addStretch()
        layout.addLayout(row)
        layout.addWidget(self._grey_note(note))
        return combo

    def _show_speed(self) -> None:
        """The speed settings of the translator in use."""
        chosen = translation.speed()
        was_applying, self._applying = self._applying, True
        self._device_combo.setCurrentIndex(max(self._device_combo.findData(chosen.device), 0))
        self._precision_combo.setCurrentIndex(max(self._precision_combo.findData(chosen.precision), 0))
        self._beam_slider.set_value(chosen.beam_size)
        self._applying = was_applying

    def _on_speed_changed(self) -> None:
        if self._applying:
            return
        chosen = translation.speed()
        chosen.device = self._device_combo.currentData()
        chosen.precision = self._precision_combo.currentData()
        chosen.beam_size = self._beam_slider.value()
        translation.reload_models()  # So the device and precision chosen are used from now on.
        self.changed.emit()

    def _language_combo(self, name: str) -> QComboBox:
        combo = QComboBox(self)
        combo.setAccessibleName(name)
        combo.setMinimumContentsLength(18)
        return combo

    def fit_panel(self) -> None:
        """The page the Download Languages panel slides over changed size."""
        self._panel.fit_to_page()

    # -- the choices ------------------------------------------------------------------------

    def _fill_combo(
        self, combo: QComboBox, available: list[tuple[str, str]], wanted: str, known: list[tuple[str, str]]
    ) -> None:
        """Only the languages that can be used now. A language chosen before that has since
        been deleted (it's in none of `known`) stays in the list, marked, so the choice isn't lost."""
        combo.blockSignals(True)
        combo.clear()
        for code, name in available:
            combo.addItem(name, code)
        if wanted and combo.findData(wanted) < 0 and wanted not in dict(known):
            combo.addItem(f"{translation.language_name(wanted)} (not downloaded)", wanted)
        if not combo.count():
            combo.addItem(NONE_YET_TEXT, "")
        combo.setCurrentIndex(max(combo.findData(wanted), 0))
        combo.setEnabled(combo.currentData() != "")
        combo.blockSignals(False)

    def _fill_from(self) -> None:
        sources = translation.available_sources()
        self._fill_combo(self._from_combo, sources, translation.settings.from_code, sources)

    def _fill_to(self) -> None:
        self._fill_combo(
            self._to_combo,
            translation.available_targets(self._from_combo.currentData() or ""),
            translation.settings.to_code,
            translation.available_targets(),
        )

    # -- settings -------------------------------------------------------------------------

    def apply_settings(self, settings: AppSettings) -> None:
        self._applying = True
        translation.settings.engine = settings.translator
        translation.settings.from_code = settings.translate_from
        translation.settings.to_code = settings.translate_to
        translation.settings.speeds = {
            engine: translation.Speed(
                device=values.get("device", "cpu"),
                precision=values.get("precision", "auto"),
                beam_size=int(values.get("beam", 4)),
            )
            for engine, values in settings.translation_speed.items()
            if isinstance(values, dict)
        }
        translation.settings.hint = settings.translation_hint
        ai_translators.load_models(settings.translation_models)
        self._hint_edit.setText(settings.translation_hint)
        self._show_speed()
        self._show_engine_kind()
        self._follow_checkbox.setChecked(settings.ocr_follows_translation)
        self._fill_from()
        self._fill_to()
        self._applying = False
        self.refresh()

    def fill_settings(self, settings: AppSettings) -> None:
        settings.translator = translation.settings.engine
        settings.ocr_follows_translation = self.ocr_follows_translation
        settings.translate_from = translation.settings.from_code
        settings.translate_to = translation.settings.to_code
        settings.translation_hint = translation.settings.hint
        settings.translation_models = ai_translators.chosen_models()
        settings.translation_speed = {
            engine: {"device": speed.device, "precision": speed.precision, "beam": speed.beam_size}
            for engine, speed in translation.settings.speeds.items()
        }

    def refresh_translator(self) -> None:
        """The translator in use was changed (on its Add-ons panel): everything here is shown for the new one."""
        self._show_speed()
        self._show_engine_kind()
        self._fill_from()
        self._fill_to()
        self.refresh()

    def _on_follow_toggled(self, checked: bool) -> None:
        self.ocr_follows_translation = checked
        if not self._applying:
            self.changed.emit()

    def _on_from_changed(self) -> None:
        if self._applying:
            return
        new = self._from_combo.currentData() or ""
        if self.source_check is not None and not self.source_check(new):
            # Cancelled: the language it was.
            self._applying = True
            self._from_combo.setCurrentIndex(max(self._from_combo.findData(translation.settings.from_code), 0))
            self._applying = False
            return
        translation.settings.from_code = new
        # What it can be translated to depends on what it's translated from.
        self._fill_to()
        self._remember()

    def _on_changed(self) -> None:
        if not self._applying:
            self._remember()

    def _remember(self) -> None:
        translation.settings.from_code = self._from_combo.currentData() or ""
        translation.settings.to_code = self._to_combo.currentData() or ""
        self.refresh()
        self.changed.emit()

    def engines_changed(self) -> None:
        """A translator was installed or removed."""
        self._applying = True
        self._show_speed()
        self._show_engine_kind()
        self._fill_from()
        self._fill_to()
        self._applying = False
        self.refresh()

    def _on_files_changed(self) -> None:
        """A language file was downloaded or deleted: what can be chosen changes."""
        self._applying = True
        self._fill_from()
        self._fill_to()
        self._applying = False
        self._remember()

    # -- what's shown ---------------------------------------------------------------------------

    def refresh(self) -> None:
        source, target = self._from_combo.currentData(), self._to_combo.currentData()
        self._get_missing_button.hide()
        if not translation.usable():
            self._ready.setText("No languages are downloaded yet. Press Download Languages to get some.")
            return
        if not source or not target:
            self._ready.setText("Choose the language to translate from and the language to translate to.")
            return
        if source == target:
            self._ready.setText("Choose two different languages.")
            return
        if translation.route(source, target) is None:
            self._ready.setText(
                f"Translating {translation.language_name(source)} to {translation.language_name(target)} "
                "isn't possible with this translator."
            )
            return
        missing = translation.missing(source, target)
        if not missing:
            self._ready.setText("")  # Nothing is missing, so nothing to say.
            return
        names = ", ".join(f"{pair.from_name} to {pair.to_name}" for pair in missing)
        size = sum(pair.size for pair in missing)
        self._ready.setText(f"To translate these, download: {names} ({format_size(size, 0)}).")
        self._get_missing_button.setEnabled(not self._panel.is_busy())
        self._get_missing_button.show()

    def _on_get_missing(self) -> None:
        source, target = self._from_combo.currentData(), self._to_combo.currentData()
        if not (source and target and source != target):
            return
        missing = translation.missing(source, target)
        if not missing:
            return
        # What is about to be downloaded, listed, before anything starts.
        lines = "\n".join(f"  {pair.from_name} to {pair.to_name}  ({format_size(pair.size)})" for pair in missing)
        box = QMessageBox(
            QMessageBox.Icon.Question,
            "Download Languages",
            f"These language files are missing:\n\n{lines}\n\nDownload them now?",
            parent=self,
        )
        download = box.addButton("Download", QMessageBox.ButtonRole.AcceptRole)
        box.addButton(QMessageBox.StandardButton.Cancel)
        box.setDefaultButton(download)
        box.exec()
        if box.clickedButton() is download:
            self._panel.slide_in(missing)

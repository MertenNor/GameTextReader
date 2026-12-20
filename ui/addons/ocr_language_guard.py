"""Warns when the language being translated from doesn't fit the OCR language, and fixes it when asked to. The
checking is done by services/ocr/ocr_language_match.py; this only asks the user and applies the answer."""
from collections.abc import Callable

from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent
from PySide6.QtWidgets import QMessageBox, QWidget

from services.ocr import ocr_language_match, ocr_service
from services.translation import translation_service
from services.ocr.ocr_preferences import OcrPreferences

TITLE = "Translation Language and OCR Language Mismatch"
# What the user answered.
CHANGED, IGNORED, CANCELLED = "changed", "ignored", "cancelled"


class OcrLanguageGuard:
    def __init__(
        self,
        prefs: OcrPreferences,
        follows_translation: Callable[[], bool],
        window: Callable[[], QWidget | None],
    ) -> None:
        self._prefs = prefs
        # Whether the OCR language changes by itself to fit the translation language (a setting).
        self._follows_translation = follows_translation
        self._window = window
        # (engine, its language, language translated from) the user chose to Ignore: not asked about again while
        # the program runs, so a read never stops for the same thing twice.
        self._ignored: set[tuple] = set()

    def check(self, source_code: str, area_engine: str = "") -> bool:
        """Looks at the language about to be translated from. False when the user cancelled, so what they were
        changing should be put back."""
        if not source_code:
            return True
        engine = self._prefs.engine_for_area(area_engine)
        match = ocr_language_match.evaluate(engine, source_code, self._prefs.language_for(engine))
        if match.kind in (ocr_language_match.OK, ocr_language_match.UNKNOWN):
            return True
        source_name = translation_service.language_name(source_code)
        engine_name = ocr_service.ENGINE_LABELS.get(engine, engine)
        if match.kind == ocr_language_match.CHANGE:
            if self._follows_translation():
                self._change(engine, match, f"OCR language changed to {match.language_name} to fit {source_name}.")
                return True
            answer = self._ask_change(engine, engine_name, source_name, match)
        else:
            answer = self._warn_missing(engine_name, source_name, match)
        if answer == IGNORED:
            self._ignored.add((engine, self._prefs.language_for(engine), ocr_language_match.base_of(source_code)))
        return answer != CANCELLED

    def check_when_reading(self, source_code: str, area_engine: str = "") -> bool:
        """The same check when an area is read (its hotkey was pressed): what was Ignored is not asked again. False
        when the user cancelled, so the read doesn't go on."""
        engine = self._prefs.engine_for_area(area_engine)
        key = (engine, self._prefs.language_for(engine), ocr_language_match.base_of(source_code))
        if key in self._ignored:
            return True
        return self.check(source_code, area_engine)

    def _change(self, engine: str, match: ocr_language_match.Match, message: str) -> None:
        self._prefs.set_language(engine, match.language_id)
        parent = self._window()
        if parent is not None:
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(parent, message))

    def _ask_change(self, engine: str, engine_name: str, source_name: str, match: ocr_language_match.Match) -> str:
        box = QMessageBox(
            QMessageBox.Icon.Question,
            TITLE,
            f"{engine_name} is set to read {match.current_name}, but you are translating from {source_name}.\n\n"
            f"For better reading accuracy, change the OCR language to {match.language_name}?",
            parent=self._window(),
        )
        change = box.addButton("Change OCR Language", QMessageBox.ButtonRole.AcceptRole)
        ignore = box.addButton("Ignore and Continue", QMessageBox.ButtonRole.DestructiveRole)
        box.addButton(QMessageBox.StandardButton.Cancel)
        box.setDefaultButton(change)
        box.exec()
        clicked = box.clickedButton()
        if clicked is change:
            self._change(engine, match, f"OCR language changed to {match.language_name}.")
            return CHANGED
        return IGNORED if clicked is ignore else CANCELLED

    def _warn_missing(self, engine_name: str, source_name: str, match: ocr_language_match.Match) -> str:
        how = (
            f"You can download it in Add-ons, {engine_name}, OCR Language Packs, or use an OCR engine that has it."
            if match.downloadable
            else "Use an OCR engine that has it, such as Windows OCR or Tesseract."
        )
        box = QMessageBox(
            QMessageBox.Icon.Warning,
            TITLE,
            f"{engine_name} does not have {source_name} installed as an OCR language.\n\n"
            f"For better reading accuracy, set the OCR language to the language you are scanning. {how}",
            parent=self._window(),
        )
        ignore = box.addButton("Ignore and Continue", QMessageBox.ButtonRole.DestructiveRole)
        box.addButton(QMessageBox.StandardButton.Cancel)
        box.setDefaultButton(ignore)
        box.exec()
        return IGNORED if box.clickedButton() is ignore else CANCELLED

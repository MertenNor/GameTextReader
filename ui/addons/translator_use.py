"""The Enable / Disable choice of one translator, as a section of its panel on the Add-ons page. One translator is
in use at a time: Enable makes this one the translator, and turning the one in use off leaves none (nothing is
translated until one is enabled). The choice itself is kept by services/translation/translation_service.py."""
from PySide6.QtCore import Signal
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent
from PySide6.QtWidgets import QFrame, QHBoxLayout, QLabel, QVBoxLayout, QWidget

from services.translation import translation_service as translation
from ui.constants import SECONDARY_TEXT_STYLE
from ui.widgets.enable_toggle import EnableToggle


class TranslatorUse(QWidget):
    # This translator was made the one in use.
    chosen = Signal()

    def __init__(self, parent: QWidget, translator: str) -> None:
        super().__init__(parent)
        self._translator = translator
        self.translator = translator
        label = translation.ENGINE_LABELS[translator]

        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(6)
        heading = QHBoxLayout()
        title = QLabel("Translator", self)
        title.setStyleSheet("font-weight: bold; font-size: 14px;")
        heading.addWidget(title)
        line = QFrame(self)
        line.setFrameShape(QFrame.Shape.HLine)
        line.setStyleSheet("color: #b9c7d6;")
        heading.addWidget(line, 1)
        layout.addLayout(heading)
        self._toggle = EnableToggle(label, self)
        self._toggle.enable_requested.connect(self._on_enable)
        self._toggle.disable_requested.connect(self._on_disable)
        layout.addWidget(self._toggle)
        note = QLabel("One translator is used at a time. Turn this one off to translate nothing, or enable another one.", self)
        note.setStyleSheet(SECONDARY_TEXT_STYLE)
        note.setWordWrap(True)
        layout.addWidget(note)
        # The translation settings (languages, language files, speed) are shown here while this is the translator in
        # use; they belong to it. For the others there is only a note.
        self._host = QVBoxLayout()
        self._host.setContentsMargins(0, 0, 0, 0)
        layout.addLayout(self._host)
        self._settings_note = QLabel("Enable this translator to see and change its translation settings.", self)
        self._settings_note.setStyleSheet(SECONDARY_TEXT_STYLE)
        self._settings_note.setWordWrap(True)
        layout.addWidget(self._settings_note)
        self.refresh()

    def host_page(self, page: QWidget) -> None:
        """Shows the translation settings page inside this panel."""
        self._host.addWidget(page)
        page.show()
        self._settings_note.hide()

    def release(self) -> None:
        """This translator is not the one in use: no settings here."""
        self._settings_note.show()

    def refresh(self) -> None:
        """Shown only while the translator can be used (it is installed, or its key is saved)."""
        self.setVisible(self._translator in translation.available_engines())
        self._toggle.show_state(translation.engine() == self._translator)

    def _on_enable(self) -> None:
        if translation.engine() != self._translator:
            translation.settings.engine = self._translator
            self.chosen.emit()
        self.refresh()

    def _on_disable(self) -> None:
        if translation.engine() == self._translator:
            # No translator is in use now: nothing is translated until one is enabled.
            translation.settings.engine = translation.ENGINE_NONE
            self.chosen.emit()
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, "Translation is off"))
        self.refresh()

"""The About window: who made the app, the license, and the libraries it uses."""
import os

from PySide6.QtCore import Qt, QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QDialog,
    QHBoxLayout,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QPlainTextEdit,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from constants import APP_DIR, APP_TITLE

COPYRIGHT_LINE = "Copyright (C) 2026 MertenNor"
LICENSE_PATH = os.path.join(APP_DIR, "LICENSE")

INTRO_TEXT = (
    "This software is built on the work of the open-source community. Below are the "
    "main libraries and projects it uses. Select one and press Open Website to visit "
    "its page."
)
LICENSE_NOTE = (
    f"{APP_TITLE} is free software, released under the GNU General Public License "
    f"version 3. {COPYRIGHT_LINE}."
)
SERVICES_NOTE = (
    "The online services you can set up in Add-ons (Google, DeepL, Microsoft, OpenAI, Gemini, Claude, "
    "ElevenLabs and OCR.space) are optional. You use them with your own account and key, under their own "
    "terms. Their names and logos belong to their owners."
)

# (name, website, what it's used for)
LIBRARIES = [
    ("Piper", "https://github.com/OHF-Voice/piper1-gpl", "Natural text-to-speech voices that work offline"),
    ("Piper voices", "https://huggingface.co/rhasspy/piper-voices", "The voices you download; each has its own license"),
    ("Kokoro", "https://huggingface.co/hexgrad/Kokoro-82M", "Very natural AI voices (the voice model)"),
    ("Kokoro ONNX files", "https://huggingface.co/onnx-community/Kokoro-82M-v1.0-ONNX", "Kokoro in the format this app runs"),
    ("kokoro-onnx", "https://github.com/thewh1teagle/kokoro-onnx", "The library that runs the Kokoro voices"),
    ("phonemizer", "https://github.com/bootphon/phonemizer", "Turns text into sounds for Kokoro"),
    ("espeak-ng", "https://github.com/espeak-ng/espeak-ng", "Turns text into sounds for Piper"),
    ("PySide6 (Qt for Python)", "https://doc.qt.io/qtforpython-6/", "The user interface"),
    ("CTranslate2", "https://github.com/OpenNMT/CTranslate2", "Runs the offline translators"),
    ("SentencePiece", "https://github.com/google/sentencepiece", "Cuts text into pieces for the translators"),
    ("Argos Translate", "https://github.com/argosopentech/argos-translate", "Offline translation (its language files)"),
    ("Opus-MT", "https://github.com/Helsinki-NLP/Opus-MT", "Offline translation by the University of Helsinki"),
    ("Tatoeba-MT", "https://github.com/Helsinki-NLP/Tatoeba-Challenge", "More offline translation models by the University of Helsinki, and others"),
    ("NLLB-200", "https://huggingface.co/facebook/nllb-200-distilled-1.3B", "Offline translation between about 200 languages, by Meta"),
    ("M2M100", "https://huggingface.co/facebook/m2m100_418M", "Offline translation between 100 languages, by Meta"),
    ("Ollama", "https://ollama.com/", "Runs AI models on this computer, for translating"),
    ("RapidOCR", "https://github.com/RapidAI/RapidOCR", "Reading text from the screen"),
    ("Tesseract", "https://github.com/tesseract-ocr/tesseract", "Reading text from the screen, if you set it up"),
    ("OpenCV", "https://opencv.org/", "Image processing for RapidOCR"),
    ("Shapely", "https://github.com/shapely/shapely", "Text shapes for RapidOCR"),
    ("pyclipper", "https://github.com/greginvm/pyclipper", "Text shapes for RapidOCR"),
    ("ONNX Runtime", "https://github.com/microsoft/onnxruntime", "Runs the OCR and speech models"),
    ("NumPy", "https://numpy.org/", "Audio and image data"),
    ("Pillow", "https://github.com/python-pillow/Pillow", "Image processing"),
    ("keyboard", "https://github.com/boppreh/keyboard", "Global hotkeys"),
    ("mouse", "https://github.com/boppreh/mouse", "Mouse button hotkeys"),
    ("winsdk", "https://github.com/pywinrt/python-winsdk", "Windows OCR and Windows voices"),
    ("pywin32", "https://github.com/mhammond/pywin32", "Windows features"),
    ("PyYAML", "https://pyyaml.org/", "Reading settings files"),
    ("certifi", "https://github.com/certifi/python-certifi", "Safe connections for downloads"),
    ("packaging", "https://github.com/pypa/packaging", "Comparing version numbers"),
    ("PyInstaller", "https://pyinstaller.org/", "Builds the single program file"),
]


class CreditsDialog(QDialog):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(f"{APP_TITLE} - About")
        self.resize(560, 560)

        layout = QVBoxLayout(self)

        heading = QLabel(f"About {APP_TITLE}", self)
        heading.setStyleSheet("font-size: 16px; font-weight: bold;")
        layout.addWidget(heading)

        for text in (INTRO_TEXT, LICENSE_NOTE, SERVICES_NOTE):
            label = QLabel(text, self)
            label.setWordWrap(True)
            layout.addWidget(label)

        self._list = QListWidget(self)
        self._list.setAccessibleName("Libraries used")
        for name, url, purpose in LIBRARIES:
            item = QListWidgetItem(f"{name}: {purpose}")
            item.setData(Qt.ItemDataRole.UserRole, url)
            self._list.addItem(item)
        self._list.setCurrentRow(0)
        self._list.itemActivated.connect(self._open_item)
        layout.addWidget(self._list, 1)

        buttons = QHBoxLayout()
        open_button = QPushButton("Open Website", self)
        open_button.setAccessibleDescription("Open the selected library's website in your browser")
        open_button.clicked.connect(lambda: self._open_item(self._list.currentItem()))
        license_button = QPushButton("License", self)
        license_button.setAccessibleDescription("Read the full license text")
        license_button.clicked.connect(self._show_license)
        close_button = QPushButton("Close", self)
        close_button.clicked.connect(self.accept)
        buttons.addWidget(open_button)
        buttons.addWidget(license_button)
        buttons.addStretch()
        buttons.addWidget(close_button)
        layout.addLayout(buttons)

        self._list.setFocus()

    @staticmethod
    def _open_item(item: QListWidgetItem | None) -> None:
        if item is not None:
            QDesktopServices.openUrl(QUrl(item.data(Qt.ItemDataRole.UserRole)))

    def _show_license(self) -> None:
        dialog = QDialog(self)
        dialog.setWindowTitle(f"{APP_TITLE} - License")
        dialog.resize(640, 560)
        layout = QVBoxLayout(dialog)
        text = QPlainTextEdit(dialog)
        text.setReadOnly(True)
        text.setAccessibleName("License text")
        try:
            with open(LICENSE_PATH, encoding="utf-8") as handle:
                text.setPlainText(handle.read())
        except OSError:
            text.setPlainText("The license file couldn't be found. You can read it at https://www.gnu.org/licenses/gpl-3.0.html")
        layout.addWidget(text)
        close_button = QPushButton("Close", dialog)
        close_button.clicked.connect(dialog.accept)
        layout.addWidget(close_button)
        dialog.exec()

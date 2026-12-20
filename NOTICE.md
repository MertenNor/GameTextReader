# GameTextReader

Copyright (C) 2026 MertenNor

GameTextReader is free software, released under the GNU General Public License
version 3 (see `LICENSE`). You can use, study, change and share it under those
terms. The source code is available at the project's GitHub page, next to every
release.

## Why GPL-3.0

Piper, which is licensed GPL-3.0, is downloaded as an add-on and runs inside the
app. Because it does, the app as a whole is released under the same license.

## Third-party software

| Software | Used for | License |
|---|---|---|
| Piper (piper-tts, https://github.com/OHF-Voice/piper1-gpl) | Text to speech with Piper voices | GPL-3.0 |
| Kokoro (model by hexgrad, https://huggingface.co/hexgrad/Kokoro-82M; ONNX files by onnx-community on Hugging Face) and kokoro-onnx (https://github.com/thewh1teagle/kokoro-onnx, the library that runs it) | Text to speech with Kokoro voices; downloaded as an add-on | Apache-2.0 (model), MIT (kokoro-onnx) |
| phonemizer | Turning text into sounds for Kokoro; downloaded with the Kokoro add-on | GPL-3.0 |
| espeak-ng (included with Piper) | Turning text into sounds for Piper | GPL-3.0 |
| Piper voices (https://huggingface.co/rhasspy/piper-voices) | Downloaded by the user; each voice has its own license, shown in its model card | Varies per voice |
| PySide6 (Qt for Python) | The user interface | LGPL-3.0 |
| CTranslate2 (https://github.com/OpenNMT/CTranslate2) and SentencePiece (https://github.com/google/sentencepiece) | Running the offline translators; downloaded with each translator add-on | MIT (CTranslate2), Apache-2.0 (SentencePiece) |
| Argos Translate language files (https://github.com/argosopentech/argos-translate) | Offline translation; downloaded by the user, one pair of languages at a time | As published by Argos Open Technologies |
| Opus-MT and Tatoeba-MT models (University of Helsinki, https://github.com/Helsinki-NLP/Opus-MT) | Offline translation; downloaded by the user, one pair of languages at a time, and made ready for CTranslate2 by this app | CC-BY 4.0 |
| NLLB-200 (Meta, https://huggingface.co/facebook/nllb-200-distilled-1.3B; made ready for CTranslate2 by OpenNMT and JustFrederik on Hugging Face) | Offline translation between about 200 languages; downloaded as an add-on | CC-BY-NC 4.0 (free for non-commercial use only) |
| M2M100 (Meta, https://huggingface.co/facebook/m2m100_418M; made ready for CTranslate2 by jncraton on Hugging Face) | Offline translation between 100 languages; downloaded as an add-on | MIT |
| Windows' own voices (through winsdk) | Speaking with the newer voices in Windows Settings | Part of Windows |
| Google Translate, Google Cloud Text-to-Speech and Cloud Vision, DeepL, Microsoft Translator, Azure Speech and Azure Vision, OCR.space, OpenAI (translating and voices), Gemini, Claude, ElevenLabs, and Ollama (a program on the user's own computer) | Online translation and voices, or translating with an AI model, with the user's own key; nothing is included in this app | Each is a service with its own terms, accepted by the user |
| RapidOCR | Reading text from the screen | Apache-2.0 |
| OpenCV (opencv-python-headless), Shapely, pyclipper and other libraries RapidOCR needs | Downloaded when the RapidOCR add-on is installed | Each keeps its own license (Apache-2.0, BSD-3-Clause, MIT and others) |
| ONNX Runtime | Running the OCR and speech models | MIT |
| NumPy | Audio and image data | BSD-3-Clause |
| Pillow | Images | MIT-CMU |
| keyboard, mouse | Hotkeys | MIT |
| winsdk | Windows OCR and speech | MIT |
| pywin32 | Windows features | PSF |
| PyYAML | Reading settings files | MIT |

The logos shown on the Add-ons tiles are downloaded from each project's or service's own website
when the tab is opened. They and the names belong to their owners.

Each of these keeps its own copyright and license. Their full license texts come
with the packages themselves.

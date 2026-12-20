"""App-wide settings (volume, OCR engine and the like) that belong to the
app itself rather than to any one layout, so loading a different layout
never changes them. No Qt/UI code here: callers load an AppSettings, change
it, and save it back.
"""
import json
import os
from dataclasses import asdict, dataclass, field, fields

from constants import APP_DOCUMENTS_DIR
from services.speech.chunk_speaker import SPLIT_SMART, START_IMMEDIATELY, START_WAIT
from services.ocr.ocr_service import MIN_CONFIDENCE_DEFAULT
from services.speech.tts_service import DEFAULT_VOLUME

SETTINGS_PATH = os.path.join(APP_DOCUMENTS_DIR, "settings.json")


@dataclass
class AppSettings:
    volume: int = DEFAULT_VOLUME
    ocr_engine: str | None = None
    # A small picture (an emoji) before or after each name in the sidebar: off by default, and on the "left" or "right".
    # Whether what the app is doing (Reading..., Generating...) also shows on the screen, not only on Read Areas.
    status_on_screen: bool = False
    # Where on-screen notices show: the middle of their top edge, [x, y] in screen pixels (empty: the usual place).
    notice_position: list = field(default_factory=list)
    # How bright on-screen notifications are, in percent.
    notice_brightness: int = 100
    # Whether the reminder to check the online services' usage shows when the app starts.
    usage_reminder: bool = True
    # A newer version of the app that the person chose to skip ("": none): the start-up check leaves it alone until a newer one comes.
    skipped_app_version: str = ""
    # The anonymous counters (layout downloads, app updates, add-on installs): off, nothing is sent.
    send_counters: bool = True
    # The first-start window was shown, how many times the program was started, and when the support reminder was last shown ("" never).
    first_start_done: bool = False
    launch_count: int = 0
    support_reminder_last: str = ""
    # Whether the rare support reminder may show at all.
    support_reminder: bool = True
    # Whether the one-time tip about hotkeys for reading the selected text was shown.
    hotkey_tip_seen: bool = False
    # The layout file that was last loaded or saved, opened again when the app starts ("" for none).
    last_layout_path: str = ""
    # Where each window was and how big, by window name (see ui/window_memory.py).
    window_geometry: dict = field(default_factory=dict)
    # Whether the one-time message about an online OCR engine finding the language itself was shown.
    online_ocr_notice_seen: bool = False
    sidebar_icons: bool = False
    sidebar_icon_side: str = "left"
    # The master hotkey turns every other hotkey on or off, and may play a sound and show a banner.
    master_hotkey: str | None = None
    master_sound: bool = True
    # How loud that sound is, in percent of the sound file.
    master_sound_volume: int = 100
    master_banner: bool = True
    # Which parts of a voice show in the dropdowns and in My Voices (see ui/voices/voice_columns.py).
    voice_format: list = field(default_factory=lambda: ["system", "name", "language", "type"])
    # Whether each voice starts with its number.
    voice_numbers: bool = True
    # What the Listen button on a voice in Voice Manager says.
    quick_listen_text: str = "How does this voice sound to you?"
    # How a controller's buttons look in hotkeys: auto (the kind of controller used), xbox or playstation.
    controller_style: str = "auto"
    # Whether the start guides are read out loud, by which voice ("" for the first in the list) and how fast.
    guide_read_aloud: bool = True
    guide_voice: str = ""
    guide_speed: int = 100
    # Whose language the names on hotkey keys are in (a keyboard id of hotkey_layout.installed_keyboards); "" follows Windows.
    key_names_keyboard: str = ""
    # Whether the OCR language changes by itself to fit the language being translated from.
    ocr_follows_translation: bool = True
    # The tesseract.exe the user chose (empty: it is looked for in the usual places).
    tesseract_path: str = ""
    # Whether a working Tesseract was ever found (so a missing one is reported as missing).
    tesseract_seen: bool = False
    # How Tesseract reads a picture: its page segmentation mode (see services/ocr/tesseract_service.py).
    tesseract_page_mode: int = 6
    # The chosen OCR language for each engine (engine id -> language id).
    ocr_languages: dict = field(default_factory=dict)
    # Leave out text the OCR engine isn't sure about (engines that say).
    ocr_skip_unsure: bool = False
    ocr_min_confidence: int = MIN_CONFIDENCE_DEFAULT
    announce_no_text: bool = True
    # What is said when a read finds no text.
    no_text_message: str = "No text found"
    # Every area translates what it reads, whether its own Translate box is ticked or not.
    always_translate: bool = False
    # A notice (the banner and the sound of the hotkeys notice) when monitoring of detection areas goes on or off.
    monitoring_notice: bool = True
    # A click outside the toolbar and the boxes closes the Area Editor.
    close_editor_on_outside_click: bool = False
    repeat_latest_hotkey: str | None = None
    stop_hotkey: str | None = None
    pause_hotkey: str | None = None
    # Opens the Area Editor (and closes it when it is open).
    edit_area_hotkey: str | None = None
    # Left/right mouse buttons can be picked as hotkeys.
    allow_mouse_left_right: bool = False
    # Hotkeys don't work while a settings window (any dialog) is open.
    disable_hotkeys_in_windows: bool = True
    # Capture from the game's own window (see screen_capture_service).
    fullscreen_mode: bool = False
    # The screens GameTextReader leaves out, by the names the computer gives them (Settings, Ignore Screens).
    ignored_screens: list = field(default_factory=list)
    # The screens there were when the person last looked at them: [name, x, y, width, height] each. When they are not the screens now
    # (one more or less, moved or another size), Ignore Screens turns yellow to say so.
    known_screens: list = field(default_factory=list)
    # How Piper and Kokoro turn text into speech (see chunk_speaker): when to start
    # speaking and how to cut the text.
    piper_start_mode: str = START_WAIT
    piper_split_mode: str = SPLIT_SMART
    kokoro_start_mode: str = START_IMMEDIATELY
    kokoro_split_mode: str = SPLIT_SMART
    # Look for a newer version of the app / newer add-ons / voices when the app starts. Off until the user turns it on.
    auto_check_app_updates: bool = False
    auto_check_addon_updates: bool = False
    auto_check_voice_updates: bool = False
    auto_check_layout_updates: bool = False
    # Translation (see translation_service): the translator, whether everything read is
    # translated, and the languages used unless a read area names its own.
    translator: str | None = None
    translate_from: str = ""
    translate_to: str = "en"
    # How each translator runs (see translation_service.Speed), by translator:
    # {"argos": {"device": "cpu", "precision": "auto", "beam": 4}}.
    translation_speed: dict = field(default_factory=dict)
    # What the text is, told to an AI translator (see translation_service.TranslationSettings.hint).
    translation_hint: str = ""
    # The model each AI translator uses, by service (see ai_translators.MODEL_CHOICES); empty: its default.
    translation_models: dict = field(default_factory=dict)


def settings_file_exists(path: str | None = None) -> bool:
    return os.path.exists(path or SETTINGS_PATH)


def load_settings(path: str | None = None) -> AppSettings:
    """Missing or unreadable file: the defaults."""
    try:
        with open(path or SETTINGS_PATH, encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, ValueError):
        return AppSettings()
    if not isinstance(data, dict):
        return AppSettings()
    known = {f.name for f in fields(AppSettings)}
    return AppSettings(**{key: value for key, value in data.items() if key in known})


def take_over_old_layout_path(settings: AppSettings) -> bool:
    """An earlier build kept the last layout's path in a file of its own. Takes it into the settings and deletes
    that file. True when the settings changed (so they should be saved)."""
    old = os.path.join(APP_DOCUMENTS_DIR, "last_layout_path.txt")
    if not os.path.isfile(old):
        return False
    try:
        with open(old, encoding="utf-8") as handle:
            path = handle.read().strip()
        os.remove(old)
    except OSError:
        return False
    if path and not settings.last_layout_path:
        settings.last_layout_path = path
    return True


def save_settings(settings: AppSettings, path: str | None = None) -> None:
    path = path or SETTINGS_PATH
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as handle:
        json.dump(asdict(settings), handle, indent=2)

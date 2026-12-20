"""The app's name and version, and where its files and its data folder are."""
import os
import sys

APP_TITLE = "GameTextReader"
APP_VERSION = "1.0"
DEVELOPER_NAME = "MertenNor"  # The GitHub name.
DEVELOPER_FULL_NAME = "Morten Gangsø"

# Where the app's own files (icons, the license) are: next to this file, or inside the
# folder a built program unpacks itself to. Not the current folder, which is wherever the
# app happened to be started from.
APP_DIR = getattr(sys, "_MEIPASS", None) or os.path.dirname(os.path.abspath(__file__))

APP_ICON_PATH = os.path.join(APP_DIR, "assets", "icon.ico")


def _get_documents_dir() -> str:
    """The user's real Documents folder. On Windows this can be moved or
    redirected away from ~/Documents (OneDrive, a custom location, etc.), so
    it's asked from Windows directly instead of assumed."""
    if os.name == "nt":
        try:
            import ctypes
            from ctypes import wintypes

            CSIDL_PERSONAL = 5  # "My Documents"
            SHGFP_TYPE_CURRENT = 0  # current, not default, value
            buf = ctypes.create_unicode_buffer(wintypes.MAX_PATH)
            ctypes.windll.shell32.SHGetFolderPathW(None, CSIDL_PERSONAL, None, SHGFP_TYPE_CURRENT, buf)
            return buf.value
        except OSError:
            pass
    return os.path.join(os.path.expanduser("~"), "Documents")


# Where this app keeps its settings, layouts and downloads. It is the same folder the previous version used: what
# that one left there is moved into a backup folder inside it (see services/system/previous_version.py).
#
# The environment variable GAMETEXTREADER_DATA_DIR points it somewhere else instead: to try the app as if it
# had never run on this computer, or to keep all of its data on a USB stick.
APP_DOCUMENTS_DIR = os.environ.get("GAMETEXTREADER_DATA_DIR") or os.path.join(
    _get_documents_dir(), "GameTextReader"
)

# Everything about layouts lives in one folder, so it is easy to find: the layouts of your own, the downloaded ones, the copies kept
# from before a layout was fitted to a screen, and the drafts of layouts being sent in. Only this folder (and the folders inside it
# that hold layouts) is looked in for layouts.
LAYOUTS_DIR = os.path.join(APP_DOCUMENTS_DIR, "Layouts")
MY_LAYOUTS_DIR = os.path.join(LAYOUTS_DIR, "My Layouts")
DOWNLOADED_LAYOUTS_DIR = os.path.join(LAYOUTS_DIR, "Downloaded")
LAYOUT_ORIGINALS_DIR = os.path.join(LAYOUTS_DIR, "Legacy")  # The copies kept of layouts as they were before they were fitted to a screen.
SUBMISSION_DRAFTS_DIR = os.path.join(LAYOUTS_DIR, "Submission Drafts")

# Where the add-ons are installed, and what the online services (Google, DeepL, OpenAI and so on) keep there:
# how much of each free amount was used, and the Google voices that were added.
ADDONS_DIR = os.path.join(APP_DOCUMENTS_DIR, "addons")
ONLINE_SERVICES_DIR = os.path.join(ADDONS_DIR, "online_services")
# What is downloaded for the add-ons after they are installed also lives in the add-ons folder: the translators'
# language files, the OCR languages, the voices (Piper's, Kokoro's imported mixes), and the pictures of the tiles.
TRANSLATION_DIR = os.path.join(ADDONS_DIR, "translation")
OCR_MODELS_DIR = os.path.join(ADDONS_DIR, "ocr_models")
VOICE_FILES_DIR = os.path.join(ADDONS_DIR, "voices")
ICONS_DIR = os.path.join(ADDONS_DIR, "icons")

# Where the previous version's files are kept after they are taken over: only ever read from, to convert what a user
# had set up there (e.g. Text Replacement rules).
PREVIOUS_VERSION_DOCUMENTS_DIR = os.path.join(APP_DOCUMENTS_DIR, "Previous GameTextReader Backup")

# The GitHub repository whose releases say which version of the app is the newest ("owner/name"). One setting: the
# update check, the changelog and the download page all use it.
UPDATE_REPO = "MertenNor/GameTextReader"
RELEASES_URL = f"https://github.com/{UPDATE_REPO}/releases/latest"
# The repository that holds the shared layouts: the approved ones in its layouts folder (a folder for each kind, and the list the
# app reads), and new ones as issues. A repository of its own, so the program's source code stays apart from the layouts.
LAYOUTS_REPO = "MertenNor/GameTextReader-Layouts"
# Addresses of services the developer runs are kept in private_config.py, which is not in the public source (see
# private_config.example.py). Without it the download counter and the feedback form are off.
try:
    import private_config as _private
except ImportError:
    _private = None
COUNTER_URL = getattr(_private, "COUNTER_URL", "")  # Where downloads are counted. Empty: nothing is counted or sent.
FEEDBACK_FORM_URL = getattr(_private, "FEEDBACK_FORM_URL", "")  # Empty: the feedback window offers only GitHub.
FEEDBACK_FORM_FIELDS = dict(getattr(_private, "FEEDBACK_FORM_FIELDS", {}))
COUNTERS_AVAILABLE = bool(COUNTER_URL)
FEEDBACK_FORM_AVAILABLE = bool(FEEDBACK_FORM_URL)

# Where people send problems and questions.
ISSUES_URL = "https://github.com/MertenNor/GameTextReader/issues"

# The video tutorials on Help & Info: (what it is about, its address). An empty address says "coming soon", so a video
# is added here once it is up.
VIDEO_LINKS = [
    ("Getting Started", ""),
    ("Read Areas and Quick Read Areas", ""),
    ("Voices", ""),
    ("Automations", ""),
    ("Layouts", ""),
]

# The program's page, and the picture that is the button to it.
PROJECT_URL = "https://github.com/MertenNor/GameTextReader"
PROJECT_IMAGE = os.path.join(APP_DIR, "assets", "Github_info.png")

SUPPORT_LINKS = [
    (os.path.join(APP_DIR, "assets", "Coffee_info.png"), "Buy me a coffee", "https://buymeacoffee.com/mertennor"),
]

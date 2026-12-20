"""The layouts on this computer: finding them in the folders where they are kept, importing files into those folders, and
converting a layout from the previous version to this app's own kind. No Qt/UI code here: the window that shows them hands this
service folders and paths and gets plain data back."""
import hashlib
import json
import logging
import os
import shutil
from dataclasses import dataclass, field

from constants import APP_DOCUMENTS_DIR, DOWNLOADED_LAYOUTS_DIR, LAYOUT_ORIGINALS_DIR, LAYOUTS_DIR, MY_LAYOUTS_DIR, SUBMISSION_DRAFTS_DIR
from services.layouts import layout_catalog_service as catalog
from services.automation import process_service
from services.layouts import layout_service
from services.layouts.layout_catalog_service import CatalogEntry

ROOT_FOLDER = LAYOUTS_DIR  # The one folder layouts are looked for in (and in the folders inside it).
MY_LAYOUTS_FOLDER = MY_LAYOUTS_DIR  # Layouts of your own: the Submit window lists it, and new layouts are saved here.
DOWNLOAD_FOLDER = DOWNLOADED_LAYOUTS_DIR  # Where layouts from the Layout Browser are saved.
ORIGINALS_FOLDER = LAYOUT_ORIGINALS_DIR  # "Legacy": how a layout was before it was fitted to this screen.
_EARLIER_ORIGINALS_FOLDER = os.path.join(LAYOUTS_DIR, "Originals")  # What the Legacy folder was called first: copies in it are still found.
# Folders inside the layouts folder that hold something other than layouts to open.
_NOT_LAYOUT_FOLDERS = (ORIGINALS_FOLDER, _EARLIER_ORIGINALS_FOLDER, SUBMISSION_DRAFTS_DIR)
FORBIDDEN_IN_NAMES = '<>:"/\\|?*'  # What a file name can't have.
MAX_FILE_BYTES = 40 * 1024 * 1024  # A file bigger than this is not read.

KIND_LAYOUT = "layout"  # Made by this app.
KIND_OLD = "old"  # From the previous version: it has to be converted first.


@dataclass
class LibraryItem:
    path: str
    name: str  # The file's name without ".json".
    kind: str  # KIND_LAYOUT or KIND_OLD.
    folder: str  # Where it is, in words: "Downloaded", or the name of the folder.
    modified: float
    entry: CatalogEntry | None  # What the preview and the tags are drawn from (None for an old layout, which has no preview).
    screen: tuple[int, int] | None  # The screen it was made for.
    program: str  # The program (.exe) it starts watching with, or "".
    program_running: bool  # Whether that program is running now. Windows can only tell what is running, not what is installed.
    watches_without_program: bool  # It starts watching with a program but no program is named.
    program_wait: int = 10  # How many seconds after that program opens that watching starts.
    size: int = 0  # How many bytes the file is.
    info: dict = field(default_factory=dict)  # What was noted when it was downloaded: version, who made it, its words, its issue on GitHub.
    last_used: str = ""  # When it was last opened, as "2026-11-08 14:32" ("" when it never was).


def _same(a: str, b: str) -> bool:
    return os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))


def make_folders() -> None:
    """Makes the layouts folder and the two folders layouts go in, when they are not there. Nothing is moved."""
    for folder in (MY_LAYOUTS_FOLDER, DOWNLOAD_FOLDER):
        try:
            os.makedirs(folder, exist_ok=True)
        except OSError:
            logging.getLogger(__name__).warning("Couldn't make the folder %s", folder, exc_info=True)


def folders_to_look_in() -> list[str]:
    """The folders layouts are looked for in: the layouts folder and every folder inside it, except the ones that hold copies and
    drafts. Layouts anywhere else on the computer are not listed."""
    found = [ROOT_FOLDER]
    for folder, subfolders, _files in os.walk(ROOT_FOLDER):
        subfolders[:] = sorted(item for item in subfolders if not any(_same(os.path.join(folder, item), skip) for skip in _NOT_LAYOUT_FOLDERS))
        found.extend(os.path.join(folder, item) for item in subfolders)
    return found


def _folder_words(folder: str) -> str:
    """Where a layout is, in words: "Downloaded", "My Layouts", or the folder's path inside the layouts folder."""
    if _same(folder, DOWNLOAD_FOLDER):
        return "Downloaded"
    if _same(folder, MY_LAYOUTS_FOLDER):
        return "My Layouts"
    if _same(folder, ROOT_FOLDER):
        return "Layouts"
    try:
        return os.path.relpath(folder, ROOT_FOLDER).replace(os.sep, " / ")
    except ValueError:
        return os.path.basename(os.path.abspath(folder)) or folder


def _read(path: str) -> dict | None:
    try:
        if os.path.getsize(path) > MAX_FILE_BYTES:
            return None
        with open(path, encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, ValueError):
        return None
    return data if isinstance(data, dict) else None


def list_layouts(folders: list[str]) -> list[LibraryItem]:
    """Every layout in the folders (not in the folders inside them), newest first. Files that are not layouts are left out.
    Slow for many large layouts: run it away from the window."""
    items: list[LibraryItem] = []
    running: dict[str, bool] = {}
    seen: set[str] = set()
    origins = catalog.all_origins()
    used = last_used_all()
    for folder in folders:
        try:
            names = sorted(os.listdir(folder))
        except OSError:
            continue
        for file in names:
            path = os.path.join(folder, file)
            key = os.path.normcase(os.path.abspath(path))
            if not file.lower().endswith(".json") or key in seen or not os.path.isfile(path):
                continue
            data = _read(path)
            if data is None:
                continue
            if data.get("format") == layout_service.FORMAT_ID:
                kind = KIND_LAYOUT
            elif "auto_read_areas" in data:
                kind = KIND_OLD
            else:
                continue
            seen.add(key)
            entry, screen, program = None, None, ""
            watches_without = False
            wait = 10
            if kind == KIND_LAYOUT:
                try:
                    stem = os.path.splitext(file)[0]
                    raw = catalog.make_entry({"name": stem, "category": "Other"}, data, "", "layouts/x.json", "0" * 64, 0, "", stem)
                    entry = catalog.parse_entry(raw)
                except Exception:  # A layout that can't be summed up is still listed, without a preview.
                    logging.getLogger(__name__).debug("Couldn't summarize %s", path, exc_info=True)
                screen_data = data.get("screen")
                if isinstance(screen_data, dict) and screen_data.get("width") and screen_data.get("height"):
                    screen = (int(screen_data["width"]), int(screen_data["height"]))
                automations = data.get("automations") or {}
                if automations.get("auto_monitor"):
                    program = str(automations.get("auto_monitor_program") or "")
                    watches_without = not program
                    wait = int(automations.get("auto_monitor_wait_seconds", 10) or 0)
            if program and program not in running:
                running[program] = process_service.is_running(program)
            items.append(LibraryItem(
                path, os.path.splitext(file)[0], kind, _folder_words(folder), os.path.getmtime(path), entry, screen, program,
                running.get(program, False), watches_without, wait, os.path.getsize(path),
                origins.get(catalog.origin_key(path)) if isinstance(origins.get(catalog.origin_key(path)), dict) else {},
                used.get(catalog.origin_key(path), ""),
            ))
    return sorted(items, key=lambda item: item.modified, reverse=True)


def is_inside_layouts(path: str) -> bool:
    """Whether the file is in the layouts folder (or a folder inside it)."""
    try:
        return os.path.commonpath([os.path.normcase(os.path.abspath(path)), os.path.normcase(os.path.abspath(ROOT_FOLDER))]) == os.path.normcase(
            os.path.abspath(ROOT_FOLDER))
    except ValueError:  # Another drive.
        return False


def is_layout_file(path: str) -> bool:
    """Whether the file is a layout (this app's, or one from the previous version)."""
    data = _read(path)
    return data is not None and (data.get("format") == layout_service.FORMAT_ID or "auto_read_areas" in data)


def is_old_layout(path: str) -> bool:
    """Whether the file is a layout from the previous version (it has to be converted before it can be opened)."""
    data = _read(path)
    return data is not None and data.get("format") != layout_service.FORMAT_ID and "auto_read_areas" in data


def _free_name(folder: str, file_name: str) -> str:
    stem, extension = os.path.splitext(file_name)
    target, number = os.path.join(folder, file_name), 1
    while os.path.exists(target):
        number += 1
        target = os.path.join(folder, f"{stem} ({number}){extension}")
    return target


def _original_in(folder: str, path: str) -> str:
    digest = hashlib.sha1(catalog.origin_key(path).encode("utf-8")).hexdigest()[:8]
    return os.path.join(folder, f"{digest} {os.path.basename(path)}")


def copy_layout(path: str, destination: str) -> str:
    """Copies a layout file into the folder `destination` (a file with that name there gets a number), leaving the original where it is.
    Returns the new path. Raises OSError."""
    os.makedirs(destination, exist_ok=True)
    target = _free_name(destination, os.path.basename(path))
    shutil.copy2(path, target)
    return target


def move_layout(path: str, destination: str) -> str:
    """Moves a layout file into the folder `destination` (a file with that name there gets a number). What the app noted about the
    file (where it was downloaded from, how it was before fitting) follows it. Returns the new path. Raises OSError."""
    os.makedirs(destination, exist_ok=True)
    target = _free_name(destination, os.path.basename(path))
    old_original = next((place for place in _original_places(path) if os.path.isfile(place)), "")
    shutil.move(path, target)
    catalog.rekey_origin(path, target)
    if old_original:
        try:
            os.makedirs(ORIGINALS_FOLDER, exist_ok=True)
            shutil.move(old_original, _original_in(ORIGINALS_FOLDER, target))
        except OSError:
            logging.getLogger(__name__).debug("Couldn't move the saved original of %s", path, exc_info=True)
    return target


def move_into_my_layouts(paths: list[str]) -> list[str]:
    """Moves layout files into My Layouts. A file that is in the layouts folder already stays where it is. Returns the new paths."""
    return [path if is_inside_layouts(path) else move_layout(path, MY_LAYOUTS_FOLDER) for path in paths]


# -- layouts kept in the places earlier builds used -------------------------------------------------------------

_OLD_DOWNLOADS = os.path.join(APP_DOCUMENTS_DIR, "Downloaded Layouts")
_OLD_ORIGINALS = os.path.join(APP_DOCUMENTS_DIR, "Layout Originals")
_OLD_DRAFTS = os.path.join(APP_DOCUMENTS_DIR, "Submission Drafts")


def _layout_files_in(folder: str) -> list[str]:
    found = []
    try:
        names = sorted(os.listdir(folder))
    except OSError:
        return found
    for name in names:
        path = os.path.join(folder, name)
        if name.lower().endswith(".json") and os.path.isfile(path):
            data = _read(path)
            if data is not None and (data.get("format") == layout_service.FORMAT_ID or "auto_read_areas" in data):
                found.append(path)
    return found


def old_places() -> dict[str, list[str]]:
    """Layouts and their files that are outside the layouts folder, in the places earlier builds used. Nothing is moved by looking.
    {"mine": layouts loose in the data folder, "downloaded": layouts in the old downloads folder, "originals": the saved originals,
    "drafts": the drafts of layouts being sent in}."""
    def files(folder: str) -> list[str]:
        try:
            return [os.path.join(folder, name) for name in sorted(os.listdir(folder)) if os.path.isfile(os.path.join(folder, name))]
        except OSError:
            return []

    return {
        "mine": _layout_files_in(APP_DOCUMENTS_DIR),
        "downloaded": [path for path in files(_OLD_DOWNLOADS) if path.lower().endswith(".json")],
        "originals": files(_OLD_ORIGINALS),
        "drafts": [path for path in files(_OLD_DRAFTS) if path.lower().endswith(".json")],
    }


def old_places_count() -> int:
    """How many layouts are in the old places (the saved originals and drafts are not counted: they go along with the layouts)."""
    found = old_places()
    return len(found["mine"]) + len(found["downloaded"])


def move_from_old_places() -> tuple[int, list[str]]:
    """Moves what old_places() finds into the layouts folder: loose layouts into My Layouts, old downloads into Downloaded, the saved
    originals and drafts into their folders. Returns how many files were moved and what could not be moved (in words)."""
    found = old_places()
    moved, problems = 0, []
    for key, destination in (("mine", MY_LAYOUTS_FOLDER), ("downloaded", DOWNLOAD_FOLDER)):
        for path in found[key]:
            try:
                target = _free_name(destination, os.path.basename(path))
                os.makedirs(destination, exist_ok=True)
                old_original = _original_in(_OLD_ORIGINALS, path)
                shutil.move(path, target)
                catalog.rekey_origin(path, target)
                if os.path.isfile(old_original):
                    os.makedirs(ORIGINALS_FOLDER, exist_ok=True)
                    shutil.move(old_original, _original_in(ORIGINALS_FOLDER, target))
                moved += 1
            except OSError as error:
                problems.append(f"{os.path.basename(path)}: {error}")
    for path in found["drafts"]:
        try:
            os.makedirs(SUBMISSION_DRAFTS_DIR, exist_ok=True)
            shutil.move(path, _free_name(SUBMISSION_DRAFTS_DIR, os.path.basename(path)))
            moved += 1
        except OSError as error:
            problems.append(f"{os.path.basename(path)}: {error}")
    for folder in (_OLD_DOWNLOADS, _OLD_ORIGINALS, _OLD_DRAFTS):  # An old folder with nothing left in it is taken away.
        try:
            os.rmdir(folder)
        except OSError:
            pass
    return moved, problems


# -- downloaded layouts that did not come from the Layout Browser ----------------------------------------------

LEFT_ALONE_FILE = os.path.join(APP_DOCUMENTS_DIR, "layout_left_alone.json")


def _left_alone() -> set[str]:
    try:
        with open(LEFT_ALONE_FILE, encoding="utf-8") as handle:
            return {str(item) for item in json.load(handle)}
    except (OSError, ValueError, TypeError):
        return set()


def leave_alone(paths: list[str]) -> None:
    """Notes that the person chose to leave these files in Downloaded, so they are not asked about them again."""
    keys = _left_alone() | {catalog.origin_key(path) for path in paths}
    try:
        with open(LEFT_ALONE_FILE, "w", encoding="utf-8") as handle:
            json.dump(sorted(keys), handle)
    except OSError:
        logging.getLogger(__name__).debug("Couldn't note the layouts left alone", exc_info=True)


def not_from_browser(items: list["LibraryItem"]) -> list["LibraryItem"]:
    """The layouts in Downloaded that were not downloaded from the Layout Browser (so they never get updates), except the ones the
    person chose to leave there."""
    left = _left_alone()
    return [
        item for item in items
        if item.folder == "Downloaded" and not catalog.download_origin_known(item.path) and catalog.origin_key(item.path) not in left
    ]


def update_download(path: str, entry: CatalogEntry, version: int | None = None) -> None:
    """Downloads the newest (or the given) version of a shared layout over the file at `path`, and notes it. The copy kept of how the
    layout was before fitting is thrown away (it no longer fits). Needs the internet; raises OSError."""
    from services.layouts import download_counter

    catalog.download_to_use(entry, path, version=version)  # Keeps the program the person chose.
    discard_original(path)
    download_counter.report_download(entry.id, version or entry.version)


def convert_old(path: str, destination: str = MY_LAYOUTS_FOLDER) -> tuple[str, list[str]]:
    """Makes this app's own kind of layout from one of the previous version, as a new file next to the others ("Name (converted).json").
    A legacy file that is in the layouts folder (a copy made when it was dropped on the app) is deleted once the new one is saved;
    one anywhere else is not touched. Returns the new path and what could not be carried over, in words. Raises OSError or ValueError
    (with a readable message) when the old file can't be read."""
    snapshot, report = layout_service.load_layout(path)
    stem = os.path.splitext(os.path.basename(path))[0]
    os.makedirs(destination, exist_ok=True)
    target, number = os.path.join(destination, f"{stem} (converted).json"), 1
    while os.path.exists(target):
        number += 1
        target = os.path.join(destination, f"{stem} (converted {number}).json")
    layout_service.save_native_layout(target, snapshot)
    if is_inside_layouts(path):
        try:
            os.remove(path)
        except OSError:
            logging.getLogger(__name__).debug("Couldn't delete the legacy layout %s after converting it", path, exc_info=True)
    notes: list[str] = []
    if report is not None:
        notes = [f"{area}: its voice {voice} is not available, so the default voice is used" for area, voice in report.unmatched_voices]
        notes += list(report.notes)
    return target, notes


def updates_by_path() -> dict[str, tuple[int, CatalogEntry]]:
    """The downloaded layouts that have a newer version shared (or should go back to an older one), by the key of their path (see layout_catalog_service.origin_key):
    (the version you have, the entry of the newest). Needs the internet; raises OSError when the list can't be read."""
    return {key: (have, entry) for key, entry, have in catalog.updates_for(catalog.load_index())}


# -- fitting to this screen, and going back ---------------------------------------------------------------------


def _original_places(path: str) -> list[str]:
    """Where the copy of how a layout was could be: in the Legacy folder, or in the folder of the name it had first."""
    return [_original_in(ORIGINALS_FOLDER, path), _original_in(_EARLIER_ORIGINALS_FOLDER, path)]


def _original_path(path: str) -> str:
    """The copy of how a layout was: where it is kept (the Legacy folder, or the first name of it), else where it would be made."""
    places = _original_places(path)
    return next((place for place in places if os.path.isfile(place)), places[0])


def original_copy(path: str) -> str | None:
    """The copy kept of how the layout was before it was fitted (None when it was not fitted)."""
    found = _original_path(path)
    return found if os.path.isfile(found) else None


def has_original(path: str) -> bool:
    """Whether the layout was fitted to this screen, so it can go back to how it was (for a downloaded layout: as downloaded)."""
    return os.path.isfile(_original_path(path))


def fit_to_screen(
    path: str, size: tuple[int, int], mode: str = layout_service.FIT_STRETCH,
    screens: list[tuple[int, int, int, int]] | None = None, pick: int = 0, target: int = 0,
) -> int:
    """Moves and resizes the boxes of the layout in the file to a screen of this size (in the way `mode` says, see
    layout_service.FIT_MODES), and says the file is for that screen. The file
    as it was is kept first (once), so it can go back. Returns how many boxes moved (0: it was made for this screen already, or it
    doesn't say). Raises OSError or ValueError (with a readable message) when the file can't be read or is from the previous version."""
    snapshot, report = layout_service.load_layout(path)
    if report is not None:
        raise ValueError("This layout is from the previous version. Convert it first.")
    moved = layout_service.scale_to_screen(snapshot, size, mode, screens, pick, target)  # In memory: the file is not written yet.
    if not moved:
        return 0
    original = _original_path(path)
    untouched = catalog.edited_since_download(path) is False
    if not os.path.exists(original):
        os.makedirs(ORIGINALS_FOLDER, exist_ok=True)
        shutil.copyfile(path, original)
    layout_service.save_native_layout(path, snapshot)
    if untouched:
        catalog.note_untouched(path)  # Fitting is not a change of the person's.
    return moved


def restore_original(path: str) -> None:
    """Puts the layout back to how it was before it was fitted (for a downloaded layout: as it was downloaded). Raises OSError."""
    original = _original_path(path)
    untouched = catalog.edited_since_download(path) is False
    shutil.copyfile(original, path)
    os.remove(original)
    if untouched:
        catalog.note_untouched(path)


def discard_original(path: str) -> None:
    """Throws away the copy of how a layout was (when the file is replaced by a fresh download, the copy no longer fits it)."""
    try:
        os.remove(_original_path(path))
    except OSError:
        pass


LAST_USED_FILE = os.path.join(APP_DOCUMENTS_DIR, "layout_last_used.json")  # When each layout was last opened, by the key of its path.


def last_used_all() -> dict[str, str]:
    """When each layout was last opened: {the key of its path: "2026-11-08 14:32"}."""
    try:
        with open(LAST_USED_FILE, encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, ValueError):
        return {}
    return {str(key): str(value) for key, value in data.items()} if isinstance(data, dict) else {}


def rename_layout(path: str, name: str) -> str:
    """Gives a layout file another name in the same folder. What the app noted about the file follows it. Returns the new path.
    Raises ValueError for a name that can't be used (with the reason), or OSError."""
    name = name.strip().rstrip(".")
    if not name:
        raise ValueError("Write a name.")
    if any(character in FORBIDDEN_IN_NAMES or ord(character) < 32 for character in name):
        raise ValueError(f"A name can't have any of these: {' '.join(FORBIDDEN_IN_NAMES)}")
    target = os.path.join(os.path.dirname(path), name + os.path.splitext(path)[1])
    if target == path:
        return path
    if os.path.exists(target) and not _same(path, target):  # Only the capital letters changing is fine.
        raise ValueError("There is a layout with that name already.")
    old_original = next((place for place in _original_places(path) if os.path.isfile(place)), "")
    os.rename(path, target)
    catalog.rekey_origin(path, target)
    if old_original:
        try:
            os.makedirs(ORIGINALS_FOLDER, exist_ok=True)
            os.replace(old_original, _original_in(ORIGINALS_FOLDER, target))
        except OSError:
            logging.getLogger(__name__).debug("Couldn't rename the saved original of %s", path, exc_info=True)
    used = last_used_all()
    when = used.pop(catalog.origin_key(path), None)
    if when is not None:
        used[catalog.origin_key(target)] = when
        try:
            with open(LAST_USED_FILE, "w", encoding="utf-8") as handle:
                json.dump(used, handle, indent=2, ensure_ascii=False)
        except OSError:
            pass
    return target


def duplicate_layout(path: str) -> str:
    """Makes a copy in My Layouts, "Name (copy)". The copy is your own: it is not tied to a download, so no update replaces it.
    Returns its path. Raises OSError."""
    os.makedirs(MY_LAYOUTS_FOLDER, exist_ok=True)
    stem, extension = os.path.splitext(os.path.basename(path))
    target = _free_name(MY_LAYOUTS_FOLDER, f"{stem} (copy){extension}")
    shutil.copyfile(path, target)
    return target


def note_opened(path: str) -> None:
    """Notes that the layout at `path` was opened now (the My Layouts list shows it as the last time it was used)."""
    import time

    used = last_used_all()
    used[catalog.origin_key(path)] = time.strftime("%Y-%m-%d %H:%M")
    try:
        with open(LAST_USED_FILE, "w", encoding="utf-8") as handle:
            json.dump(used, handle, indent=2, ensure_ascii=False)
    except OSError:
        logging.getLogger(__name__).debug("Couldn't note when a layout was opened", exc_info=True)


def forget(path: str) -> None:
    """Cleans up after a layout file was deleted: the copy of how it was, the note of where it was downloaded from, and when it was opened."""
    for place in _original_places(path):
        try:
            os.remove(place)
        except OSError:
            pass
    catalog.forget_origin(path)
    used = last_used_all()
    if used.pop(catalog.origin_key(path), None) is not None:
        try:
            with open(LAST_USED_FILE, "w", encoding="utf-8") as handle:
                json.dump(used, handle, indent=2, ensure_ascii=False)
        except OSError:
            pass


def remove_file(path: str) -> None:
    """Deletes a layout file for good (the window tries the recycle bin first). Raises OSError."""
    os.remove(path)
    forget(path)


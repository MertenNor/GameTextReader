"""Updating the program by itself. No Qt/UI code here: callers ask whether it can be done, download the new program file, and then hand
over to a small helper that swaps the files once the program has closed.

Only the built program (a single .exe on Windows) can do this. Run from source, the app says where to get the new version instead.
Each release on GitHub carries the built .exe, and its SHA-256 is in the release notes (or GitHub's own record of the file). The file is
downloaded to a temporary place and only used when its checksum matches. The old program is kept until the new one has started, and is
put back when the new one does not start."""
import hashlib
import logging
import os
import shutil
import subprocess
import sys
import tempfile
import urllib.parse
import urllib.request
from collections.abc import Callable

from services.addons.addon_service import Cancelled
from services.system import web
from services.system.app_update_service import Release

log = logging.getLogger(__name__)

CHUNK = 256 * 1024
TIMEOUT = 30
START_CHECK_SECONDS = 20  # How long the helper waits to see the new program running before it puts the old one back.


def running_exe() -> str | None:
    """The path of the built program that is running, or None when this runs from source (or not on Windows)."""
    if sys.platform == "win32" and getattr(sys, "frozen", False):
        return os.path.abspath(sys.executable)
    return None


def can_update(release: Release | None) -> bool:
    """Whether this program can replace itself with this release: it is the built program, and the release has a file and a checksum."""
    return bool(release and running_exe() and release.exe_url and release.exe_sha256)


def download(release: Release, on_progress: Callable[[float], None], is_cancelled: Callable[[], bool], folder: str | None = None) -> str:
    """Downloads the release's program file to a new temporary folder and checks it. Gives the path. Raises Cancelled, or OSError /
    ValueError with a readable message (nothing is kept then)."""
    if not (release.exe_url and release.exe_sha256):
        raise ValueError("This release has no program file with a checksum, so it can't be installed from here.")
    host = (urllib.parse.urlparse(release.exe_url).hostname or "").lower()
    if not release.exe_url.startswith("https://") or not (host == "github.com" or host.endswith((".github.com", ".githubusercontent.com"))):
        raise ValueError("The update file is not on GitHub, so it was not used.")
    made_folder = folder is None
    folder = folder or tempfile.mkdtemp(prefix="gametextreader-update-")
    path = os.path.join(folder, release.exe_name or "update.exe")
    request = urllib.request.Request(release.exe_url, headers={"User-Agent": web.USER_AGENT})
    digest = hashlib.sha256()
    done = 0
    try:
        with web.urlopen(request, TIMEOUT) as response, open(path, "wb") as handle:
            total = int(response.headers.get("Content-Length") or release.exe_size or 0)
            while chunk := response.read(CHUNK):
                if is_cancelled():
                    raise Cancelled
                handle.write(chunk)
                digest.update(chunk)
                done += len(chunk)
                if total:
                    on_progress(min(done / total, 1.0))
    except Cancelled:
        _remove(path, folder if made_folder else None)
        raise
    except (OSError, TimeoutError) as error:
        _remove(path, folder if made_folder else None)
        raise OSError(f"The download stopped{web.explain(error)}. Check your internet connection and try again.") from error
    if digest.hexdigest() != release.exe_sha256.lower():
        _remove(path, folder if made_folder else None)
        raise ValueError("The downloaded file didn't match its checksum, so it was not used. Nothing was changed.")
    on_progress(1.0)
    return path


def _remove(path: str, folder: str | None = None) -> None:
    """Deletes a file, and the folder it was in when that was made for it (nothing is left in the temporary place)."""
    try:
        os.remove(path)
    except OSError:
        pass
    if folder:
        shutil.rmtree(folder, ignore_errors=True)


def helper_script(pid: int, exe: str, new_file: str, helper_path: str) -> str:
    """The text of the small helper (a Windows batch file): it waits for the program (pid) to close, keeps the old file next to it,
    puts the new one in its place, starts it, and when the new one is running deletes the old one and itself. When the new one does
    not start, the old one is put back and started again."""
    name = os.path.basename(exe)
    old = exe + ".old"
    sleep = "ping -n 2 127.0.0.1 >nul"  # One second (timeout would need a console).
    lines = [
        "@echo off",
        "chcp 65001 >nul",  # The file is UTF-8: a name with letters like ø or é in a path stays right.
        "set tries=0",
        ":waitclose",
        f'tasklist /FI "PID eq {pid}" 2>nul | find "{pid}" >nul',
        "if errorlevel 1 goto closed",
        "set /a tries+=1",
        "if %tries% GTR 60 goto done",
        sleep,
        "goto waitclose",
        ":closed",
        f'if exist "{old}" del /f /q "{old}"',
        f'move /y "{exe}" "{old}" >nul || goto done',
        f'move /y "{new_file}" "{exe}" >nul || goto restore',
        f'start "" "{exe}"',
        "set seen=0",
        ":checkstart",
        sleep,
        "set /a seen+=1",
        f'tasklist /FI "IMAGENAME eq {name}" 2>nul | find /i "{name}" >nul',
        "if not errorlevel 1 goto started",
        f"if %seen% GTR {START_CHECK_SECONDS} goto restore",
        "goto checkstart",
        ":started",
        "ping -n 6 127.0.0.1 >nul",
        f'del /f /q "{old}" >nul 2>&1',
        "goto done",
        ":restore",
        f'if exist "{old}" move /y "{old}" "{exe}" >nul',
        f'start "" "{exe}"',
        ":done",
        '(goto) 2>nul & del "%~f0"',
    ]
    return "\r\n".join(lines) + "\r\n"


def start_helper(new_file: str) -> None:
    """Starts the helper that swaps the files. The caller closes the program right after this. Raises OSError (and nothing is changed)
    when this is not the built program or the helper can't be started."""
    exe = running_exe()
    if exe is None:
        raise OSError("Only the built program can update itself.")
    folder = os.path.dirname(new_file)
    helper = os.path.join(folder, "gametextreader-update.cmd")
    with open(helper, "w", encoding="utf-8", newline="") as handle:
        handle.write(helper_script(os.getpid(), exe, new_file, helper))
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)  # The helper outlives this program on its own.
    # The new program must unpack itself fresh, not reuse the files of the one that is closing.
    environment = {**os.environ, "PYINSTALLER_RESET_ENVIRONMENT": "1"}
    subprocess.Popen(["cmd.exe", "/c", helper], creationflags=flags, close_fds=True, cwd=folder, env=environment)  # noqa: S603 - our own file
    log.info("Update helper started for %s", new_file)

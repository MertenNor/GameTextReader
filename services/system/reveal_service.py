"""Shows a file in the file manager of the computer with the file picked (highlighted) in its folder. No Qt/UI code here: callers hand this
service a path. Where the file manager can't pick a file, the folder is opened."""
import logging
import os
import subprocess
import sys


def command_for(path: str) -> list[str] | None:
    """The command that shows the file picked in its folder, or None when this computer has no way to pick it."""
    path = os.path.abspath(path)
    if sys.platform == "win32":
        return ["explorer", "/select,", path]  # The comma and the path are separate arguments, so a path with spaces works.
    if sys.platform == "darwin":
        return ["open", "-R", path]
    return None


def reveal(path: str) -> bool:
    """Opens the folder of the file with the file picked. Returns whether a file manager was started (False: the caller opens the folder)."""
    if not os.path.exists(path):
        return False
    command = command_for(path)
    if command is None:
        return False
    try:
        subprocess.Popen(command)  # Explorer ends with a code that is not 0 even when it worked: it is not looked at.
    except OSError:
        logging.getLogger(__name__).warning("Couldn't show %s in the file manager", path, exc_info=True)
        return False
    return True

"""Opening a folder in the computer's file browser. No Qt/UI code here: the one place that knows how each
system does it."""
import os
import subprocess
import sys


def open_folder(path: str) -> None:
    """Shows the folder in the file browser, making it first if it isn't there yet."""
    os.makedirs(path, exist_ok=True)
    if sys.platform == "win32":
        os.startfile(path)
    else:
        subprocess.Popen(["xdg-open", path])

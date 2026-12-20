"""Which programs are running, and which one is in front. No Qt/UI code here: callers ask by the program's file name
(like "game.exe", compared without regard to upper and lower case). The Windows and Linux differences stay in this
file."""
import logging
import os
import subprocess
import sys

if sys.platform == "win32":
    import ctypes
    from ctypes import wintypes

    _TH32CS_SNAPPROCESS = 0x00000002
    _PROCESS_QUERY_LIMITED_INFORMATION = 0x1000

    class _ProcessEntry(ctypes.Structure):
        _fields_ = [
            ("dwSize", wintypes.DWORD),
            ("cntUsage", wintypes.DWORD),
            ("th32ProcessID", wintypes.DWORD),
            ("th32DefaultHeapID", ctypes.c_size_t),
            ("th32ModuleID", wintypes.DWORD),
            ("cntThreads", wintypes.DWORD),
            ("th32ParentProcessID", wintypes.DWORD),
            ("pcPriClassBase", ctypes.c_long),
            ("dwFlags", wintypes.DWORD),
            ("szExeFile", ctypes.c_wchar * 260),
        ]


def running_programs() -> list[str]:
    """The file names of the programs that are running now (like "game.exe"), each once, sorted."""
    try:
        if sys.platform == "win32":
            return _running_windows()
        output = subprocess.run(["ps", "-e", "-o", "comm="], capture_output=True, text=True, timeout=5).stdout
        return sorted({os.path.basename(line.strip()) for line in output.splitlines() if line.strip()}, key=str.lower)
    except (OSError, subprocess.SubprocessError, ValueError):
        logging.getLogger(__name__).debug("Couldn't list the running programs", exc_info=True)
        return []


def taskbar_programs() -> list[str]:
    """The file names of the programs that have a window on the taskbar now (like "game.exe"), each once, sorted.
    Where that can't be told, every running program."""
    if sys.platform != "win32":
        return running_programs()
    try:
        return _taskbar_windows()
    except (OSError, AttributeError, ValueError):
        logging.getLogger(__name__).debug("Couldn't list the programs on the taskbar", exc_info=True)
        return running_programs()


def _taskbar_windows() -> list[str]:
    user, kernel = ctypes.windll.user32, ctypes.windll.kernel32
    dwm = ctypes.windll.dwmapi
    kernel.OpenProcess.restype = wintypes.HANDLE
    gw_owner, gwl_exstyle, ws_ex_toolwindow, ws_ex_appwindow, dwmwa_cloaked = 4, -20, 0x80, 0x40000, 14
    names: set[str] = set()

    def on_window(window, _parameter) -> bool:
        # A window the taskbar shows: visible, with a title, not owned by another window, not a tool window (unless it
        # asks to be on the taskbar), and not one Windows hides (a closed app that is still loaded).
        if not user.IsWindowVisible(window) or user.GetWindowTextLengthW(window) == 0:
            return True
        style = user.GetWindowLongW(window, gwl_exstyle)
        if user.GetWindow(window, gw_owner) and not style & ws_ex_appwindow:
            return True
        if style & ws_ex_toolwindow and not style & ws_ex_appwindow:
            return True
        cloaked = wintypes.DWORD()
        if dwm.DwmGetWindowAttribute(window, dwmwa_cloaked, ctypes.byref(cloaked), ctypes.sizeof(cloaked)) == 0 and cloaked.value:
            return True
        process_id = wintypes.DWORD()
        user.GetWindowThreadProcessId(window, ctypes.byref(process_id))
        handle = kernel.OpenProcess(_PROCESS_QUERY_LIMITED_INFORMATION, False, process_id.value)
        if not handle:
            return True
        try:
            size = wintypes.DWORD(1024)
            buffer = ctypes.create_unicode_buffer(size.value)
            if kernel.QueryFullProcessImageNameW(handle, 0, buffer, ctypes.byref(size)):
                names.add(os.path.basename(buffer.value))
        finally:
            kernel.CloseHandle(handle)
        return True

    callback_type = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    user.EnumWindows(callback_type(on_window), 0)
    return sorted(names, key=str.lower)


def _running_windows() -> list[str]:
    kernel = ctypes.windll.kernel32
    kernel.CreateToolhelp32Snapshot.restype = wintypes.HANDLE
    snapshot = kernel.CreateToolhelp32Snapshot(_TH32CS_SNAPPROCESS, 0)
    if snapshot in (None, wintypes.HANDLE(-1).value):
        return []
    names: set[str] = set()
    try:
        entry = _ProcessEntry()
        entry.dwSize = ctypes.sizeof(_ProcessEntry)
        found = kernel.Process32FirstW(snapshot, ctypes.byref(entry))
        while found:
            names.add(entry.szExeFile)
            found = kernel.Process32NextW(snapshot, ctypes.byref(entry))
    finally:
        kernel.CloseHandle(snapshot)
    return sorted(names, key=str.lower)


def is_running(program: str) -> bool:
    """Whether a program with this file name is running."""
    wanted = os.path.basename(program).lower()
    return bool(wanted) and any(name.lower() == wanted for name in running_programs())


def foreground_program() -> str:
    """The file name of the program whose window is in front ("" if that can't be told)."""
    if sys.platform != "win32":
        return ""
    try:
        user = ctypes.windll.user32
        kernel = ctypes.windll.kernel32
        window = user.GetForegroundWindow()
        process_id = wintypes.DWORD()
        user.GetWindowThreadProcessId(window, ctypes.byref(process_id))
        kernel.OpenProcess.restype = wintypes.HANDLE
        handle = kernel.OpenProcess(_PROCESS_QUERY_LIMITED_INFORMATION, False, process_id.value)
        if not handle:
            return ""
        try:
            size = wintypes.DWORD(1024)
            buffer = ctypes.create_unicode_buffer(size.value)
            if not kernel.QueryFullProcessImageNameW(handle, 0, buffer, ctypes.byref(size)):
                return ""
            return os.path.basename(buffer.value)
        finally:
            kernel.CloseHandle(handle)
    except (OSError, AttributeError, ValueError):
        logging.getLogger(__name__).debug("Couldn't tell the program in front", exc_info=True)
        return ""


def is_in_front(program: str) -> bool:
    """Whether the program with this file name is the one in front."""
    wanted = os.path.basename(program).lower()
    return bool(wanted) and foreground_program().lower() == wanted

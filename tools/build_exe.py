"""Builds GameTextReader as a Windows program with PyInstaller. Run it from the project
folder, with a Python that has the libraries in requirements.txt and PyInstaller
(PyInstaller is only for building, so it isn't in requirements.txt):

    python tools/build_exe.py              one file: dist/GameTextReader.exe, with the app's
                                           icons and license packed inside it
    python tools/build_exe.py --folder     a folder instead (dist/GameTextReader/): starts
                                           faster, but it's a folder of files
    python tools/build_exe.py --selftest   also builds dist-selftest/frozen_selftest.exe, a
                                           program that checks the built one's parts work
    python tools/build_exe.py --log-level DEBUG
                                           how much PyInstaller says (INFO is the default;
                                           DEBUG and TRACE say more)
    python tools/build_exe.py --scan-addons FOLDER
                                           lists the standard modules the libraries under
                                           FOLDER import (to update ADDON_STDLIB)

The add-on libraries (Piper, Kokoro, RapidOCR) are not part of the program: it downloads
them when they're installed from the Add-ons tab, so they must not be installed in the
Python that builds it. No Qt/UI code here.
"""
import os
import shutil
import sys
import time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# Parts of Qt this app never uses. PyInstaller only packs what's imported, so these are
# a safety net against a library pulling in a huge part of Qt.
UNUSED_QT = [
    "QtWebEngineCore", "QtWebEngineWidgets", "QtWebEngineQuick", "QtWebChannel", "QtWebSockets",
    "QtQuick", "QtQuickWidgets", "QtQuick3D", "QtQml", "Qt3DCore", "Qt3DRender", "Qt3DInput",
    "Qt3DLogic", "Qt3DAnimation", "Qt3DExtras", "QtCharts", "QtDataVisualization", "QtGraphs",
    "QtMultimedia", "QtMultimediaWidgets", "QtPdf", "QtPdfWidgets", "QtSql", "QtTest",
    "QtBluetooth", "QtNfc", "QtPositioning", "QtLocation", "QtSensors", "QtSerialPort",
    "QtSerialBus", "QtRemoteObjects", "QtScxml", "QtStateMachine", "QtTextToSpeech",
    "QtDesigner", "QtHelp", "QtUiTools", "QtHttpServer", "QtSpatialAudio", "QtVirtualKeyboard",
]
UNUSED_OTHER = ["tkinter", "matplotlib", "scipy", "pandas", "pytest", "IPython", "notebook"]

# Imported only by name at run time (COM), so PyInstaller can't see them. win32timezone is loaded by win32cred itself when a
# saved credential is read (it turns the time the credential was written into a date), so a computer that has a key saved needs it.
HIDDEN_IMPORTS = ["win32com.client", "pythoncom", "pywintypes", "win32cred", "win32timezone"]

# The add-ons' libraries are downloaded later, so PyInstaller can't look inside them: the
# standard Python modules they import, and onnxruntime (which only they use), have to be
# packed for them. Made by `python tools/build_exe.py --scan-addons <folder of installed
# add-ons>`; the self-test (--selftest) fails when something is missing, so run it after
# changing an add-on's libraries. Left out on purpose: GUI and test modules, and ones that
# only exist on Linux.
ADDON_STDLIB = [
    "__future__", "_collections_abc", "_ctypes", "_multiprocessing", "_socket", "_winapi",
    "abc", "argparse", "array", "ast", "asyncio", "asyncio.coroutines", "atexit", "base64",
    "binascii", "bisect", "bz2", "calendar", "codecs", "collections", "collections.abc",
    "concurrent", "concurrent.futures", "concurrent.futures._base",
    "concurrent.futures.process", "contextlib", "contextvars", "copy", "copyreg", "csv",
    "ctypes", "ctypes.util", "dataclasses", "datetime", "decimal", "difflib", "dis", "email",
    "email.errors", "email.parser", "email.utils", "encodings.aliases", "encodings.idna",
    "enum", "errno", "faulthandler", "functools", "gc", "glob", "gzip", "hashlib", "hmac", "html",
    "http", "http.client", "http.cookiejar", "http.cookies", "importlib", "importlib.metadata",
    "importlib.resources", "importlib.util", "inspect", "io", "ipaddress", "itertools", "json",
    "keyword", "linecache", "locale", "logging", "lzma", "math", "mimetypes", "mmap", "msvcrt",
    "multiprocessing", "multiprocessing.connection", "multiprocessing.context",
    "multiprocessing.pool", "multiprocessing.popen_spawn_win32", "multiprocessing.process",
    "multiprocessing.queues", "multiprocessing.reduction", "netrc", "ntpath", "numbers",
    "opcode", "operator", "optparse", "os", "os.path", "pathlib", "pickle", "platform",
    "posixpath", "pprint", "queue", "random", "re", "runpy", "select", "shlex", "shutil",
    "signal", "socket", "ssl", "stat", "string", "struct", "subprocess", "sys", "sysconfig",
    "tarfile", "tempfile", "textwrap", "threading", "time", "tokenize", "traceback", "types",
    "typing", "unicodedata", "urllib", "urllib.parse", "urllib.request", "uuid", "warnings",
    "wave", "weakref", "winreg", "xml.dom.minidom", "zipfile", "zlib",
]
COLLECT_ALL = ["onnxruntime"]
# The list of trusted certificate authorities the app brings (see services/system/web.py).
COLLECT_DATA = ["certifi"]
# numpy's old names, still there as stand-ins. OpenCV (part of RapidOCR) asks for
# numpy.core.multiarray, and nothing in the app does, so it would be left out.
ADDON_NUMPY = ["numpy.core", "numpy.core.multiarray", "numpy.core.umath", "numpy.core._multiarray_umath", "numpy.core.numeric"]


def _common(name: str, windowed: bool, onefile: bool, dist: str, entry: str, log_level: str) -> list[str]:
    arguments = [
        "--noconfirm", "--clean", "--log-level", log_level,
        "--name", name,
        "--distpath", os.path.join(ROOT, dist),
        "--workpath", os.path.join(ROOT, "build", "pyinstaller", name),
        "--specpath", os.path.join(ROOT, "build"),
        "--paths", ROOT,
        "--add-data", f"{os.path.join(ROOT, 'assets')}{os.pathsep}assets",
        "--add-data", f"{os.path.join(ROOT, 'LICENSE')}{os.pathsep}.",
        "--add-data", f"{os.path.join(ROOT, 'NOTICE.md')}{os.pathsep}.",
    ]
    arguments.append("--onefile" if onefile else "--onedir")
    if windowed:
        arguments += ["--windowed", "--icon", os.path.join(ROOT, "assets", "icon.ico")]
    for module in UNUSED_QT:
        arguments += ["--exclude-module", f"PySide6.{module}"]
    for module in UNUSED_OTHER:
        arguments += ["--exclude-module", module]
    for module in HIDDEN_IMPORTS + ADDON_STDLIB + ADDON_NUMPY:
        arguments += ["--hidden-import", module]
    for module in COLLECT_ALL:
        arguments += ["--collect-all", module]
    for module in COLLECT_DATA:
        arguments += ["--collect-data", module]
    arguments.append(os.path.join(ROOT, entry))
    return arguments


def _remove(path: str) -> None:
    """Deletes a file or a folder if it's there."""
    if os.path.isdir(path):
        shutil.rmtree(path, ignore_errors=True)
    elif os.path.exists(path):
        os.remove(path)


def _size(path: str) -> float:
    """The size of a file or a folder, in megabytes."""
    if os.path.isfile(path):
        return os.path.getsize(path) / 1e6
    return sum(os.path.getsize(os.path.join(folder, name)) for folder, _, names in os.walk(path) for name in names) / 1e6


def scan_addons(folder: str) -> list[str]:
    """The standard Python modules imported by the Python files under a folder (a folder of
    installed add-ons), skipping the ones that can't be used here."""
    import ast

    skip = ("tkinter", "unittest", "doctest", "pydoc", "posix", "_posix", "typing.io", "ctypes.macholib")
    found: set[str] = set()
    for root, _, names in os.walk(folder):
        for name in names:
            if not name.endswith(".py"):
                continue
            try:
                with open(os.path.join(root, name), encoding="utf-8", errors="replace") as handle:
                    tree = ast.parse(handle.read())
            except SyntaxError:
                continue
            for node in ast.walk(tree):
                if isinstance(node, ast.Import):
                    found.update(alias.name for alias in node.names)
                elif isinstance(node, ast.ImportFrom) and node.level == 0 and node.module:
                    found.add(node.module)
    return sorted(
        module for module in found if module.split(".")[0] in sys.stdlib_module_names and not module.startswith(skip)
    )


def main() -> int:
    if "--scan-addons" in sys.argv:
        print(" ".join(scan_addons(sys.argv[sys.argv.index("--scan-addons") + 1])))
        return 0
    try:
        import PyInstaller.__main__ as pyinstaller
    except ImportError:
        print("PyInstaller isn't installed in this Python. Install it first: python -m pip install pyinstaller")
        return 2
    onefile = "--folder" not in sys.argv
    log_level = sys.argv[sys.argv.index("--log-level") + 1] if "--log-level" in sys.argv else "INFO"
    started = time.time()
    # What an earlier build of the other kind left (a folder, or a single file) would only
    # sit there looking like the current one.
    _remove(os.path.join(ROOT, "dist", "GameTextReader" if onefile else "GameTextReader.exe"))
    _remove(os.path.join(ROOT, "dist-selftest", "frozen_selftest" if onefile else "frozen_selftest.exe"))
    pyinstaller.run(_common("GameTextReader", True, onefile, "dist", "main.py", log_level))
    built = os.path.join(ROOT, "dist", "GameTextReader.exe" if onefile else "GameTextReader")
    print(f"\nBuilt {built}: {_size(built):.0f} MB in {time.time() - started:.0f} s")
    if "--selftest" in sys.argv:
        # Built the same way as the program, so it shows what that one can and can't do.
        pyinstaller.run(_common("frozen_selftest", False, onefile, "dist-selftest", "tools/frozen_selftest.py", log_level))
        tested = os.path.join("dist-selftest", "frozen_selftest.exe" if onefile else os.path.join("frozen_selftest", "frozen_selftest.exe"))
        print(f"Self-test program: {os.path.join(ROOT, tested)}")
    # PyInstaller's work files and the .spec files it writes; the next build makes them again.
    _remove(os.path.join(ROOT, "build"))
    return 0


if __name__ == "__main__":
    sys.exit(main())

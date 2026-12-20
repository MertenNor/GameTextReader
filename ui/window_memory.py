"""Remembers where each window was and how big, so it opens there next time. The places are kept in the app's
settings (the main window attaches them with attach()). Call remember(window, name) once for a window. A window
whose screen is gone (a monitor was unplugged) opens on a screen that is there, and one that was partly off the
screen is moved back in."""
import json
import os
from collections.abc import Callable

from PySide6.QtCore import QEvent, QObject, QPoint, QRect, Qt, QTimer
from PySide6.QtGui import QGuiApplication
from PySide6.QtWidgets import QWidget

from constants import APP_DOCUMENTS_DIR

SAVE_DELAY_MS = 500
# Less than this showing on a screen and the window is counted as off every screen.
MIN_VISIBLE = (120, 60)
MIN_SIZE = (100, 50)
# Where an earlier build kept them, in a file of its own.
_OLD_PATH = os.path.join(APP_DOCUMENTS_DIR, "window_sizes.json")

# The remembered windows by name, shared with the app's settings, and how to save those.
_store: dict = {}
_save: Callable[[], None] | None = None
# Set to open every window at its starting size and place, and to leave what is remembered alone (see main.py).
ignore_saved = False


def attach(store: dict, save: Callable[[], None]) -> None:
    """Keeps the windows' places in `store` (a dict that is part of the settings) and calls `save` to write them.
    What an earlier build kept in its own file is taken in once."""
    global _store, _save
    _store, _save = store, save
    if not os.path.isfile(_OLD_PATH):
        return
    try:
        with open(_OLD_PATH, encoding="utf-8") as handle:
            old = json.load(handle)
        os.remove(_OLD_PATH)
    except (OSError, ValueError):
        return
    if isinstance(old, dict):
        for name, state in old.items():
            _store.setdefault(name, state)
        save()


def _fit(rect: QRect) -> QRect | None:
    """The rectangle moved and shrunk to lie fully on the screen it is mostly on, or None when it is on no screen."""
    best, best_area = None, 0
    for screen in QGuiApplication.screens():
        area = screen.availableGeometry()
        shown = area.intersected(rect)
        if shown.width() >= MIN_VISIBLE[0] and shown.height() >= MIN_VISIBLE[1] and shown.width() * shown.height() > best_area:
            best, best_area = area, shown.width() * shown.height()
    if best is None:
        return None
    width, height = min(rect.width(), best.width()), min(rect.height(), best.height())
    x = min(max(rect.x(), best.left()), best.right() - width + 1)
    y = min(max(rect.y(), best.top()), best.bottom() - height + 1)
    return QRect(x, y, width, height)


class _Saver(QObject):
    def __init__(self, window: QWidget, name: str) -> None:
        super().__init__(window)
        self._window = window
        self._name = name
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.setInterval(SAVE_DELAY_MS)
        self._timer.timeout.connect(self.save)

    def eventFilter(self, watched, event) -> bool:
        kind = event.type()
        if kind in (QEvent.Type.Move, QEvent.Type.Resize) and self._window.isVisible():
            self._timer.start()
        elif kind == QEvent.Type.Close:
            self.save()
        return False

    def save(self) -> None:
        window = self._window
        maximized = bool(window.windowState() & Qt.WindowState.WindowMaximized)
        rect = window.normalGeometry() if maximized else window.geometry()
        if rect.width() < MIN_SIZE[0] or rect.height() < MIN_SIZE[1]:
            return
        state = {"x": rect.x(), "y": rect.y(), "w": rect.width(), "h": rect.height(), "maximized": maximized}
        if _store.get(self._name) == state:
            return
        _store[self._name] = state
        if _save is not None:
            try:
                _save()
            except OSError:
                pass  # The place isn't remembered this time; nothing else depends on it.


def remember(window: QWidget, name: str) -> None:
    """Puts the window where and as big as it was last time, and keeps track of it from now on."""
    if ignore_saved:
        # Starting size, in the middle of the main screen: not where the system happens to put it.
        screen = QGuiApplication.primaryScreen()
        if screen is not None:
            area = screen.availableGeometry()
            window.move(area.center() - QPoint(window.width() // 2, window.height() // 2))
        return
    state = _store.get(name)
    if isinstance(state, dict):
        try:
            rect = QRect(int(state["x"]), int(state["y"]), int(state["w"]), int(state["h"]))
        except (KeyError, TypeError, ValueError):
            rect = None
        if rect is not None and rect.width() >= MIN_SIZE[0] and rect.height() >= MIN_SIZE[1]:
            fitted = _fit(rect)
            if fitted is not None:
                window.setGeometry(fitted)
            else:
                # Its screen is gone: it keeps its size, and Qt puts it on a screen that is there.
                screen = QGuiApplication.primaryScreen()
                area = screen.availableGeometry() if screen is not None else rect
                window.resize(min(rect.width(), area.width()), min(rect.height(), area.height()))
            if state.get("maximized"):
                window.setWindowState(window.windowState() | Qt.WindowState.WindowMaximized)
    window.installEventFilter(_Saver(window, name))

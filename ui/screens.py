"""Which screens of this computer GameTextReader uses. The person can leave some out (Settings, Ignore Screens): the area editors, the
previews, the frozen screen picture and the fitting of layouts then look only at the screens that are used. The screens are named as the
computer names them ("\\\\.\\DISPLAY1"), so a choice stays when the computer starts again."""
from dataclasses import dataclass

from PySide6.QtCore import QRect
from PySide6.QtGui import QGuiApplication, QScreen

_ignored: set[str] = set()


@dataclass(frozen=True)
class ScreenInfo:
    id: str  # The name the computer gives it.
    number: int  # 1, 2, 3... left to right.
    rect: QRect  # Where it is on the desktop.
    main: bool


def all_screens() -> list[ScreenInfo]:
    """Every connected screen, left to right."""
    primary = QGuiApplication.primaryScreen()
    ordered = sorted(QGuiApplication.screens(), key=lambda screen: (screen.geometry().x(), screen.geometry().y()))
    return [ScreenInfo(screen.name(), number, screen.geometry(), screen is primary) for number, screen in enumerate(ordered, start=1)]


def snapshot() -> list[list]:
    """The screens as they are now, to remember: [name, x, y, width, height] each, left to right."""
    return [[info.id, info.rect.x(), info.rect.y(), info.rect.width(), info.rect.height()] for info in all_screens()]


def describe_change(known: list, now: list) -> str:
    """In words how the screens now differ from the ones that were known, or "" when they are the same (or none were known yet)."""
    if not known:
        return ""
    before, after = {tuple(item) for item in known}, {tuple(item) for item in now}
    if before == after:
        return ""
    if len(now) > len(known):
        count = len(now) - len(known)
        return f"You have {len(now)} screens now, {count} more than before."
    if len(now) < len(known):
        count = len(known) - len(now)
        return f"You have {len(now)} screen{'s' if len(now) != 1 else ''} now, {count} fewer than before."
    return "A screen has another size or place than before."


def set_ignored(ids: list[str]) -> None:
    """The screens that are left out (by their names)."""
    _ignored.clear()
    _ignored.update(str(item) for item in ids)


def ignored_ids() -> list[str]:
    return sorted(_ignored)


def screens_in_use() -> list[QScreen]:
    """The screens that are used: all of them except the ignored ones. Never empty (when every screen is ignored, they are all used)."""
    everything = list(QGuiApplication.screens())
    used = [screen for screen in everything if screen.name() not in _ignored]
    return used or everything


def rects_in_use() -> list[QRect]:
    return [screen.geometry() for screen in screens_in_use()]

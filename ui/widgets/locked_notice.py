"""A switched-off control that still says why when it is clicked. A disabled widget gets no clicks in Qt, so a see-through
cover sits over it while it is locked and tells the user what to do instead."""
from collections.abc import Callable

from PySide6.QtCore import QEvent, QObject
from PySide6.QtWidgets import QMessageBox, QWidget


class LockedClickCover(QWidget):
    def __init__(self, target: QWidget, on_click: Callable[[], None]) -> None:
        """target: the control that is switched off while locked. on_click: what happens when it is clicked then."""
        super().__init__(target.parentWidget())
        self._target = target
        self._on_click = on_click
        self._locked = False
        target.installEventFilter(self)
        self.hide()

    def set_locked(self, locked: bool) -> None:
        self._locked = locked
        self._follow()

    def eventFilter(self, watched: QObject, event: QEvent) -> bool:
        if watched is self._target and event.type() in (
            QEvent.Type.Move, QEvent.Type.Resize, QEvent.Type.Show, QEvent.Type.Hide, QEvent.Type.ParentChange,
            QEvent.Type.EnabledChange,
        ):
            self._follow()
        return False

    def _follow(self) -> None:
        """Sits exactly over the control while it is locked and showing."""
        if self.parentWidget() is not self._target.parentWidget() and self._target.parentWidget() is not None:
            self.setParent(self._target.parentWidget())  # The control was moved into another place: so is the cover.
        self.setGeometry(self._target.geometry())
        show = self._locked and self._target.isVisibleTo(self.parentWidget())
        self.setVisible(show)
        if show:
            self.raise_()

    def mousePressEvent(self, event) -> None:
        self._on_click()


class DisabledCover(LockedClickCover):
    """The same for a control that is greyed out whenever it can't be used (not only for one reason): the cover is
    there while the control is switched off, and says why when it is clicked. message gives the words for the reason it
    is off now ("" says nothing, for a control that is only busy)."""

    def __init__(self, target: QWidget, message: Callable[[], str], title: str = "Not Available Now") -> None:
        super().__init__(target, self._say)
        self._message = message
        self._title = title
        target.destroyed.connect(self.deleteLater)
        self._follow()

    def _follow(self) -> None:
        # Switched off itself (not just because the page behind a panel is).
        self._locked = not self._target.isEnabledTo(self.parentWidget())
        super()._follow()

    def _say(self) -> None:
        text = self._message()
        if text:
            QMessageBox.information(self.window(), self._title, text)

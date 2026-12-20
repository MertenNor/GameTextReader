"""Scrolling a page with the mouse wheel must not change a dropdown or number box
the pointer happens to pass over. A control with this only reacts to the wheel
once it has been clicked or tabbed into; before that the wheel scrolls the page."""
from PySide6.QtCore import QEvent, QObject, Qt
from PySide6.QtWidgets import QWidget


class _IgnoreWheelUnlessFocused(QObject):
    def eventFilter(self, watched: QObject, event: QEvent) -> bool:
        if event.type() == QEvent.Type.Wheel and not watched.hasFocus():
            # Ignored, so it goes on to the scroll area behind.
            event.ignore()
            return True
        return False


_FILTER = _IgnoreWheelUnlessFocused()


def ignore_wheel_unless_focused(widget: QWidget) -> None:
    # Without this a wheel turn would also focus the control, which is how it
    # would start reacting.
    widget.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
    widget.installEventFilter(_FILTER)

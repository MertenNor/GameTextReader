"""A stand-in for the on-screen notice that can be dragged (or moved with the arrow keys) to where the notice
should show. It has three buttons: Default (notices go back to the usual place), Set (place it here) and
Cancel. Enter also sets, Esc cancels."""
from PySide6.QtCore import QPoint, Qt, Signal
from PySide6.QtWidgets import QHBoxLayout, QLabel, QPushButton, QVBoxLayout, QWidget

STEP = 10
BIG_STEP = 50


class NoticePlacement(QWidget):
    # Where it was set: the middle of its top edge, in screen pixels.
    placed = Signal(int, int)
    # Default was pressed: notices go back to the usual place.
    default_requested = Signal()
    cancelled = Signal()

    def __init__(self) -> None:
        super().__init__(
            None,
            Qt.WindowType.Tool | Qt.WindowType.FramelessWindowHint | Qt.WindowType.WindowStaysOnTopHint,
        )
        self.setObjectName("noticePlacement")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.setStyleSheet(
            "#noticePlacement { background-color: rgba(30, 30, 30, 235); border: 3px dashed #ffffff; border-radius: 10px; }"
            "QLabel { color: #ffffff; font-size: 20px; font-weight: bold; background: transparent; }"
        )
        self.setCursor(Qt.CursorShape.SizeAllCursor)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.setAccessibleName("Notice placement")
        self.setAccessibleDescription("Move with the arrow keys. Set places it, Default uses the usual place, Cancel closes.")
        self._grab: QPoint | None = None

        layout = QVBoxLayout(self)
        layout.setContentsMargins(24, 12, 24, 12)
        text = QLabel("Drag this to where you want\nnotifications to appear", self)
        text.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(text)
        buttons = QHBoxLayout()
        for label, slot in (("Default", self._on_default), ("Set", self._finish), ("Cancel", self._on_cancel)):
            button = QPushButton(label, self)
            button.setCursor(Qt.CursorShape.ArrowCursor)
            button.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
            button.clicked.connect(slot)
            buttons.addWidget(button)
        layout.addLayout(buttons)

    def start(self, x: int, y: int) -> None:
        """Shows it with the middle of its top edge at this point."""
        self.adjustSize()
        self.move(x - self.width() // 2, y)
        self.show()
        self.raise_()
        self.activateWindow()
        self.setFocus()

    def _finish(self) -> None:
        self.hide()
        self.placed.emit(self.x() + self.width() // 2, self.y())

    def _on_default(self) -> None:
        self.hide()
        self.default_requested.emit()

    def _on_cancel(self) -> None:
        self.hide()
        self.cancelled.emit()

    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self._grab = event.globalPosition().toPoint() - self.pos()

    def mouseMoveEvent(self, event) -> None:
        if self._grab is not None:
            self.move(event.globalPosition().toPoint() - self._grab)

    def mouseReleaseEvent(self, event) -> None:
        self._grab = None

    def keyPressEvent(self, event) -> None:
        step = BIG_STEP if event.modifiers() & Qt.KeyboardModifier.ShiftModifier else STEP
        moves = {
            Qt.Key.Key_Left: (-step, 0), Qt.Key.Key_Right: (step, 0), Qt.Key.Key_Up: (0, -step), Qt.Key.Key_Down: (0, step),
        }
        key = event.key()
        if key in moves:
            self.move(self.x() + moves[key][0], self.y() + moves[key][1])
        elif key in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            self._finish()
        elif key == Qt.Key.Key_Escape:
            self._on_cancel()
        else:
            super().keyPressEvent(event)

"""A part of a panel that opens and closes: a line with its name and how many things are in it, and the part under it."""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QFrame, QHBoxLayout, QPushButton, QVBoxLayout, QWidget


class FoldSection(QWidget):
    """A part of the panel that opens and closes: a line with its name and how many things are in it, and the part under it.
    always_open: no line, the part is just shown (the reviewer's panel, where each part has a tick of its own).
    line: whether there is a divider line above its name."""

    def __init__(self, title: str, parent: QWidget, always_open: bool = False, line: bool = True) -> None:
        super().__init__(parent)
        self._title = title
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(4)
        self.button = QPushButton(self)
        self.button.setCheckable(True)
        self.button.setFlat(True)
        self.button.setCursor(Qt.CursorShape.PointingHandCursor)
        self.button.setStyleSheet("text-align: left; font-weight: bold; font-size: 13px; padding: 6px 4px 6px 3px; border: 0;")
        self.button.toggled.connect(self._toggled)
        self.button.setVisible(not always_open)
        # The line above the title, then the title, and the rest of the line (pressing it opens and closes too).
        self._line = QFrame(self)
        self._line.setFrameShape(QFrame.Shape.HLine)
        self._line.setStyleSheet("color: #dde1e6;")
        self._line.setVisible(line and not always_open)
        outer.addWidget(self._line)
        header = QHBoxLayout()
        header.setContentsMargins(0, 0, 0, 0)
        header.setSpacing(0)
        header.addWidget(self.button, 0)
        rest = QPushButton(self)
        rest.setFlat(True)
        rest.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        rest.setCursor(Qt.CursorShape.PointingHandCursor)
        rest.setStyleSheet("border: 0; background: transparent;")
        rest.clicked.connect(self.button.toggle)
        rest.setVisible(not always_open)
        header.addWidget(rest, 1)
        outer.addLayout(header)
        self.content = QWidget(self)
        self.body = QVBoxLayout(self.content)
        self.body.setContentsMargins(0, 0, 0, 0)
        self.body.setSpacing(6)
        outer.addWidget(self.content)
        self._always_open = always_open
        self.content.setVisible(always_open)
        self.set_count(None)

    def set_count(self, count: int | None) -> None:
        """How many things are in it (None: not said). Shown after the name."""
        self._count = count
        self._toggled(self.button.isChecked())

    def _toggled(self, open_: bool) -> None:
        if not self._always_open:
            self.content.setVisible(open_)
        count = f"   ({self._count})" if self._count is not None else ""
        arrow = "▾" if open_ else "▸"
        self.button.setText(f"{arrow}  {self._title}{count}")
        self.button.setAccessibleName(f"{self._title}" + (f", {self._count}" if self._count is not None else ""))
        self.button.setAccessibleDescription("Press to show or hide")

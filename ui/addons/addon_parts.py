"""The libraries an installed add-on is made of, with their versions: a line that folds the list open and closed."""
from PySide6.QtCore import QSize, Qt
from PySide6.QtWidgets import QAbstractItemView, QFrame, QHBoxLayout, QLabel, QListWidget, QListWidgetItem, QPushButton, QVBoxLayout, QWidget

_TAG_STYLE = "background-color: #fff2a8; color: #5c4a00; border: 1px solid #d4b400; border-radius: 3px; padding: 0px 4px;"
_SMALL_TAG_STYLE = _TAG_STYLE + " font-size: 10px; padding: 0px 3px;"
_INDENT = 18


class AddonParts(QWidget):
    """Shown only for an add-on with more than its main library. Closed until the user opens it."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setStyleSheet("background: transparent;")
        self._shown: tuple = ()
        self._updates = 0

        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(2)

        self.toggle = QPushButton(self)
        self.toggle.setCheckable(True)
        self.toggle.setStyleSheet("QPushButton { border: none; text-align: left; padding: 2px 0px; } QPushButton:focus { border: 1px solid #3b82f6; }")
        self.toggle.toggled.connect(self._on_toggled)
        header = QHBoxLayout()
        header.setSpacing(6)
        header.addWidget(self.toggle)
        # Next to the line when any package has an update (the line's accessible name says it too).
        self._header_tag = QLabel("Update Available", self)
        self._header_tag.setStyleSheet(_SMALL_TAG_STYLE)
        self._header_tag.hide()
        header.addWidget(self._header_tag, 0, Qt.AlignmentFlag.AlignVCenter)
        header.addStretch()
        layout.addLayout(header)

        self.list = QListWidget(self)
        self.list.setFrameShape(QFrame.Shape.NoFrame)
        self.list.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        self.list.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.list.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.list.setAccessibleName("Packages of this add-on")
        self.list.hide()
        layout.addWidget(self.list)
        self.hide()

    def show_parts(self, main_name: str, parts: tuple[str, ...], newest: tuple[str, ...]) -> None:
        """parts and newest are "name==version", the first of parts being the main library. A part with a newer version
        in `newest` gets a New tag; those are listed first, after the main one."""
        if len(parts) < 2:
            self.hide()
            self._shown = ()
            return
        key = (main_name, parts, newest)
        self.show()
        if key == self._shown:
            return
        self._shown = key
        latest = dict(pin.split("==", 1) for pin in newest)
        rows = []
        for position, pin in enumerate(parts):
            name, _, version = pin.partition("==")
            new = latest.get(name, "")
            if not new or _numbers(new) <= _numbers(version):
                new = ""
            rows.append((position == 0, main_name if position == 0 else name, version, new))
        rows[1:] = sorted(rows[1:], key=lambda row: not row[3])
        self._updates = sum(1 for row in rows if row[3])

        self.list.clear()
        height = 0
        width = 0
        for is_main, name, version, new in rows:
            row = QWidget()
            line = QHBoxLayout(row)
            line.setContentsMargins(0 if is_main else _INDENT, 1, 0, 1)
            text = QLabel(f"{name}  {version} \N{RIGHTWARDS ARROW} {new}" if new else f"{name}  {version}", row)
            text.setTextFormat(Qt.TextFormat.PlainText)
            if is_main:
                font = text.font()
                font.setBold(True)
                text.setFont(font)
            line.addWidget(text)
            if new:
                tag = QLabel("New", row)
                tag.setStyleSheet(_TAG_STYLE)
                line.addWidget(tag)
            line.addStretch()
            item = QListWidgetItem(self.list)
            item.setData(Qt.ItemDataRole.AccessibleTextRole, f"{name}, {version}, update to {new}" if new else f"{name}, {version}")
            size = row.sizeHint()
            item.setSizeHint(QSize(size.width(), size.height()))
            self.list.setItemWidget(item, row)
            height += size.height()
            width = max(width, size.width())
        # Tall enough for every row (the panel around it scrolls); room for a sideways slider when a name is long.
        self.list.setFixedHeight(height + 2 * self.list.frameWidth() + self.list.horizontalScrollBar().sizeHint().height())
        self._label()

    def _label(self) -> None:
        arrow = "\N{BLACK DOWN-POINTING TRIANGLE}" if self.toggle.isChecked() else "\N{BLACK RIGHT-POINTING POINTER}"
        self.toggle.setText(f"{arrow} Packages")
        self._header_tag.setVisible(bool(self._updates))
        update = f", {self._updates} with an update" if self._updates else ""
        self.toggle.setAccessibleName(f"Packages{update}, {'shown' if self.toggle.isChecked() else 'hidden'}")

    def _on_toggled(self, shown: bool) -> None:
        self.list.setVisible(shown)
        self._label()

    def focused(self) -> bool:
        return self.toggle.hasFocus() or self.list.hasFocus()


def _numbers(version: str) -> tuple[int, ...]:
    return tuple(int(piece) for piece in version.split(".") if piece.isdigit())

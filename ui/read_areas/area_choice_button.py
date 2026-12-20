"""A big choice button with a larger bold title and its description under it, as the New Area pop-up shows them. A
button's own text is all one size, so this draws the button as usual and writes the two texts over it. The button's
text stays the title and description in plain words, for whatever reads it."""
from PySide6.QtCore import QRect, Qt
from PySide6.QtGui import QFontMetrics
from PySide6.QtWidgets import QPushButton, QStyle, QStyleOptionButton, QStylePainter, QWidget

TITLE_EXTRA_POINTS = 3
GAP = 4


class AreaChoiceButton(QPushButton):
    def __init__(self, title: str, description: str, parent: QWidget, left: int = 12, right: int = 128) -> None:
        super().__init__(f"{title}\n{description}", parent)
        self._title = title
        self._description = description
        # How much room is kept free at each side (the picture sits in the room at the right).
        self._left = left
        self._right = right

    def paintEvent(self, event) -> None:
        painter = QStylePainter(self)
        option = QStyleOptionButton()
        self.initStyleOption(option)
        option.text = ""
        painter.drawControl(QStyle.ControlElement.CE_PushButton, option)

        title_font = self.font()
        title_font.setBold(True)
        title_font.setPointSizeF(title_font.pointSizeF() + TITLE_EXTRA_POINTS)
        area = QRect(self._left, 6, max(self.width() - self._left - self._right, 40), max(self.height() - 12, 10))
        title_height = QFontMetrics(title_font).height()
        description_box = QFontMetrics(self.font()).boundingRect(
            0, 0, area.width(), 10_000, int(Qt.TextFlag.TextWordWrap), self._description
        )
        top = area.top() + max((area.height() - (title_height + GAP + description_box.height())) // 2, 0)
        painter.setPen(self.palette().buttonText().color())
        painter.setFont(title_font)
        painter.drawText(QRect(area.left(), top, area.width(), title_height), int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter), self._title)
        painter.setFont(self.font())
        painter.drawText(
            QRect(area.left(), top + title_height + GAP, area.width(), description_box.height()),
            int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop | Qt.TextFlag.TextWordWrap),
            self._description,
        )

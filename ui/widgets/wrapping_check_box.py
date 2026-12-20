"""A check box whose text wraps onto more lines when there is not room for it on one. A plain QCheckBox never wraps,
so a long label keeps its page from getting narrower. Screen readers still get the text as the box's name."""
from PySide6.QtCore import QRect, QSize, Qt
from PySide6.QtWidgets import QCheckBox, QLabel, QSizePolicy, QStyle, QStyleOptionButton, QStylePainter, QWidget

# The narrowest the text is let to get before the page has to stop shrinking.
MIN_TEXT_WIDTH = 140


class WrappingCheckBox(QCheckBox):
    def __init__(self, text: str = "", parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._text = ""
        self._label = QLabel(self)
        self._label.setWordWrap(True)
        # Clicks on the text go to the check box, like the text of a normal one.
        self._label.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
        policy = QSizePolicy(QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Preferred)
        policy.setHeightForWidth(True)
        self.setSizePolicy(policy)
        self.setText(text)

    def text(self) -> str:
        return self._text

    def setText(self, text: str) -> None:
        self._text = text
        self._label.setText(text)
        self.setAccessibleName(text)
        self.updateGeometry()

    def _offset(self) -> int:
        """Where the text starts: after the box and the gap the style leaves."""
        style = self.style()
        return style.pixelMetric(QStyle.PixelMetric.PM_IndicatorWidth, None, self) + style.pixelMetric(
            QStyle.PixelMetric.PM_CheckBoxLabelSpacing, None, self
        )

    def _first_line(self) -> int:
        """The height of the row the box sits in: its first line of text."""
        indicator = self.style().pixelMetric(QStyle.PixelMetric.PM_IndicatorHeight, None, self)
        return max(indicator, self._label.fontMetrics().height())

    def hitButton(self, position) -> bool:
        """A press anywhere on the box or its text switches it. (Qt counts only the box and the text it draws itself,
        and this one draws its text in a label, so it would be the box alone.)"""
        return self.rect().contains(position)

    def hasHeightForWidth(self) -> bool:
        return True

    def heightForWidth(self, width: int) -> int:
        return max(self._first_line(), self._label.heightForWidth(max(width - self._offset(), 1)))

    def sizeHint(self) -> QSize:
        text = self._label.sizeHint()
        return QSize(self._offset() + text.width(), self.heightForWidth(self._offset() + text.width()))

    def minimumSizeHint(self) -> QSize:
        return QSize(self._offset() + MIN_TEXT_WIDTH, self._first_line())

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        offset = self._offset()
        self._label.setGeometry(offset, 0, max(self.width() - offset, 1), self.height())
        self._label.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop)

    def paintEvent(self, event) -> None:
        # The box and its focus outline, level with the first line of text.
        painter = QStylePainter(self)
        option = QStyleOptionButton()
        self.initStyleOption(option)
        option.text = ""
        option.rect = QRect(0, 0, self.width(), self._first_line())
        painter.drawControl(QStyle.ControlElement.CE_CheckBox, option)

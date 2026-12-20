"""A one-line label that cuts its text with "..." when there is not room for all of it (the whole text is its tooltip)."""
from PySide6.QtCore import QSize, Qt
from PySide6.QtWidgets import QLabel, QWidget


class ElidedLabel(QLabel):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._full = ""

    def set_full_text(self, text: str) -> None:
        self._full = text
        self._fit()

    def full_text(self) -> str:
        return self._full

    def _fit(self) -> None:
        shown = self.fontMetrics().elidedText(self._full, Qt.TextElideMode.ElideRight, max(self.width(), 10))
        super().setText(shown)
        self.setToolTip(self._full if shown != self._full else "")

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._fit()

    def sizeHint(self) -> QSize:
        return QSize(self.fontMetrics().horizontalAdvance(self._full) + 6, super().sizeHint().height())

    def minimumSizeHint(self) -> QSize:
        return QSize(0, super().minimumSizeHint().height())


class ElidedParagraph(QLabel):
    """A few lines of text, cut with "..." at the end of the last line when there is more than fits (the whole text is its
    tooltip). The words are wrapped here, to the width it has."""

    def __init__(self, lines: int = 2, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._full = ""
        self._lines = lines
        self.setWordWrap(False)
        self.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop)
        self.setMinimumWidth(10)

    def set_full_text(self, text: str) -> None:
        self._full = text
        self._fit()

    def _fit(self) -> None:
        """Writes the text in lines the width of the label: a line break in the text starts a new line, and what does not fit in the
        lines there are room for is cut with "..." at the end of the last one."""
        metrics = self.fontMetrics()
        self.setFixedHeight(metrics.lineSpacing() * self._lines + 2)
        width = max(self.width(), 20)
        lines: list[str] = []
        for paragraph in self._full.split("\n"):
            current = ""
            for word in paragraph.split():
                trial = f"{current} {word}".strip()
                if metrics.horizontalAdvance(trial) <= width or not current:
                    current = trial
                    continue
                lines.append(current)
                current = word
            if current:
                lines.append(current)
        shown = lines[: self._lines]
        if len(lines) > self._lines:
            shown[-1] = f"{shown[-1]} {' '.join(lines[self._lines:])}"  # The rest, so the "..." comes at the end of what is cut.
        shown = [metrics.elidedText(line, Qt.TextElideMode.ElideRight, width) for line in shown]
        text = "\n".join(shown)
        super().setText(text)
        self.setToolTip(self._full if " ".join(text.split()) != " ".join(self._full.split()) else "")

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._fit()

    def sizeHint(self) -> QSize:
        return QSize(100, self.fontMetrics().lineSpacing() * self._lines + 2)

    def minimumSizeHint(self) -> QSize:
        return QSize(10, self.fontMetrics().lineSpacing() * self._lines + 2)

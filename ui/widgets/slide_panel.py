"""A panel that slides in from the right edge of a page, over it, with the rest of the
page veiled in gray. It closes with Escape, its own Close button, a click on the
veil or a click anywhere else outside it (another tab, say). The panels themselves
fill in what's in them; this only does the sliding, so they all behave the same."""
from PySide6.QtCore import QAbstractAnimation, QEasingCurve, QEvent, QPropertyAnimation, QRect, Qt, Signal
from PySide6.QtGui import QColor, QPainter, QPalette
from PySide6.QtWidgets import QApplication, QFrame, QWidget

SLIDE_MS = 200
# The veil over the rest of the page while a panel is open: black this see-through (0 to 255).
VEIL_COLOR = QColor(0, 0, 0, 70)
# The line down a panel's left edge.
EDGE_COLOR = QColor("#b9c7d6")


class _Veil(QWidget):
    """Covers the page behind an open panel, so what's behind it can't be clicked, and a
    click on it closes the panel."""

    def __init__(self, parent: QWidget, on_click) -> None:
        super().__init__(parent)
        self._on_click = on_click
        # Keyboard focus stays in the panel, not on the veil.
        self.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.hide()

    def paintEvent(self, event) -> None:
        QPainter(self).fillRect(self.rect(), VEIL_COLOR)

    def mousePressEvent(self, event) -> None:
        self._on_click()


class SlidePanel(QFrame):
    closed = Signal()

    # Widest it gets, in pixels. A panel that needs more room overrides
    # panel_width() instead.
    PANEL_WIDTH = 520
    # True: it comes up from the bottom edge, as wide as panel_width() and as tall as panel_height().
    FROM_BOTTOM = False

    def __init__(self, parent: QWidget, object_name: str) -> None:
        super().__init__(parent)
        self.setObjectName(object_name)
        # The white background and the left edge are drawn here and not set with a stylesheet:
        # a stylesheet on a panel sends every widget inside it through Qt's slow stylesheet
        # drawing, which made opening a panel stutter.
        palette = self.palette()
        palette.setColor(QPalette.ColorRole.Window, QColor("white"))
        self.setPalette(palette)
        self.setAutoFillBackground(True)
        self.hide()
        self._animation: QPropertyAnimation | None = None
        self._closing = False
        self._veil = _Veil(parent, self.slide_out)
        # Gets the focus when the panel opens; set by the panel.
        self.focus_widget: QWidget | None = None

    def paintEvent(self, event) -> None:
        super().paintEvent(event)
        painter = QPainter(self)
        painter.setPen(EDGE_COLOR)
        if self.FROM_BOTTOM:
            painter.drawLine(0, 0, self.width(), 0)
        else:
            painter.drawLine(0, 0, 0, self.height())

    def panel_width(self, page_width: int) -> int:
        return min(self.PANEL_WIDTH, page_width)

    def panel_height(self, page_height: int) -> int:
        """How tall it is: the whole page for one from the right, what it needs for one from the bottom."""
        if self.FROM_BOTTOM:
            return min(self.sizeHint().height(), page_height)
        return page_height

    def _open_rect(self, page: QRect) -> QRect:
        width, height = self.panel_width(page.width()), self.panel_height(page.height())
        return QRect(page.width() - width, page.height() - height, width, height)

    def _closed_rect(self, page: QRect) -> QRect:
        """Where it waits, just outside the page: past the right edge, or under the bottom edge."""
        open_rect = self._open_rect(page)
        if self.FROM_BOTTOM:
            return QRect(open_rect.x(), page.height(), open_rect.width(), open_rect.height())
        return QRect(page.width(), 0, open_rect.width(), open_rect.height())

    def slide_in(self) -> None:
        if self.isVisible() and not self._closing:
            return  # Already open: opening it again would slide it in a second time.
        if self._animation is not None:
            try:
                self._animation.stop()  # Was on its way out: it stays.
            except RuntimeError:
                pass  # It had finished, and Qt had already deleted it.
        self._closing = False
        page = self.parentWidget().rect()
        self._veil.setGeometry(page)
        self._veil.show()
        self._veil.raise_()
        self.setGeometry(self._closed_rect(page))
        self.show()
        self.raise_()
        self._animate(self._open_rect(page))
        if self.focus_widget is not None:
            self.focus_widget.setFocus()
        # Watches for clicks anywhere, to close on a click outside.
        QApplication.instance().installEventFilter(self)

    def can_close(self) -> bool:
        """Whether it may close now. A panel with something unsaved asks the user here."""
        return True

    def slide_out(self) -> None:
        if not self.isVisible() or self._closing or not self.can_close():
            return
        self._closing = True
        QApplication.instance().removeEventFilter(self)
        # Tell the page first, so it moves focus back to its own button
        # while this is still showing. Hiding a panel that holds the
        # focus would otherwise send focus to the sidebar's first tab,
        # which switches the page.
        self.closed.emit()
        page = self.parentWidget().rect()
        self._animate(self._closed_rect(page), then=self._on_slid_out)

    def is_sliding(self) -> bool:
        try:
            return self._animation is not None and self._animation.state() == QAbstractAnimation.State.Running
        except RuntimeError:
            return False  # The animation finished and Qt already deleted it.

    def fit_to_page(self) -> None:
        """Keep it pinned to the right edge when the page is resized."""
        if self.isVisible():
            page = self.parentWidget().rect()
            self._veil.setGeometry(page)
            self.setGeometry(self._open_rect(page))

    def keyPressEvent(self, event) -> None:
        if event.key() == Qt.Key.Key_Escape:
            self.slide_out()
        else:
            super().keyPressEvent(event)

    def _animate(self, target: QRect, then=None) -> None:
        animation = QPropertyAnimation(self, b"geometry", self)
        animation.setDuration(SLIDE_MS)
        animation.setStartValue(self.geometry())
        animation.setEndValue(target)
        animation.setEasingCurve(QEasingCurve.Type.OutCubic)
        if then is not None:
            animation.finished.connect(then)
        animation.start(QPropertyAnimation.DeletionPolicy.DeleteWhenStopped)
        self._animation = animation

    def _on_slid_out(self) -> None:
        self.hide()
        self._veil.hide()
        self._closing = False

    def eventFilter(self, watched, event) -> bool:
        if event.type() == QEvent.Type.MouseButtonPress and self.isVisible():
            clicked = QApplication.widgetAt(event.globalPosition().toPoint())
            # Only clicks in this app's main window count; clicks in its
            # pop-ups (e.g. "Delete Greek?") don't close it.
            if (
                clicked is not None
                and clicked.window() is self.window()
                and not self.isAncestorOf(clicked)
                and clicked is not self
                and not self._is_in_other_panel(clicked)
            ):
                self.slide_out()
        return False

    def _is_in_other_panel(self, widget: QWidget) -> bool:
        """Whether a click landed on another panel or its veil, opened over this one: that panel
        handles it, and this one stays."""
        while widget is not None:
            if isinstance(widget, _Veil) or (isinstance(widget, SlidePanel) and widget is not self):
                return True
            widget = widget.parentWidget()
        return False

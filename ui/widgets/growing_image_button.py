"""A button that is a picture and grows a little, with a springy bounce, while the pointer is over it or it has the
keyboard focus. Pressing it shows it at its normal size until it is let go. It is a normal button underneath, so a screen reader and the keyboard treat it like any other."""
from PySide6.QtCore import QEasingCurve, QRectF, QSize, Qt, QVariantAnimation
from PySide6.QtGui import QPainter, QPen, QPixmap
from PySide6.QtWidgets import QPushButton, QWidget

# How much bigger the picture gets, and how long growing and shrinking take.
GROW_FACTOR = 1.08
GROW_MS = 320
SHRINK_MS = 260
# How far past its full size the picture swings before it settles (a bigger number is springier).
OVERSHOOT = 5.0


class GrowingImageButton(QPushButton):
    def __init__(self, picture: QPixmap, size: QSize, parent: QWidget | None = None) -> None:
        """size: how big the picture is when it is not grown. The button leaves room around it to grow into."""
        super().__init__(parent)
        self._pixmap = picture
        self._picture_size = size
        room = QSize(round(size.width() * (GROW_FACTOR - 1)) + 8, round(size.height() * (GROW_FACTOR - 1)) + 8)
        self.setFixedSize(size + room)
        self.setFlat(True)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setStyleSheet("QPushButton { border: none; background: transparent; }")
        self._scale = 1.0
        self._animation = QVariantAnimation(self)
        self._animation.valueChanged.connect(self._on_scale)

    def _on_scale(self, value: float) -> None:
        self._scale = value
        self.update()

    def _animate_to(self, target: float) -> None:
        self._animation.stop()
        self._animation.setStartValue(self._scale)
        self._animation.setEndValue(target)
        growing = target > self._scale
        # Growing swings a little past full size and settles back: the bounce. Shrinking is smooth.
        curve = QEasingCurve(QEasingCurve.Type.OutBack if growing else QEasingCurve.Type.InOutQuad)
        if growing:
            curve.setOvershoot(OVERSHOOT)
        self._animation.setEasingCurve(curve)
        self._animation.setDuration(GROW_MS if growing else SHRINK_MS)
        self._animation.start()

    def mousePressEvent(self, event) -> None:
        self._animation.stop()
        self._scale = 1.0
        self.update()
        super().mousePressEvent(event)

    def mouseReleaseEvent(self, event) -> None:
        super().mouseReleaseEvent(event)
        if self.underMouse():
            self._animate_to(GROW_FACTOR)

    def enterEvent(self, event) -> None:
        self._animate_to(GROW_FACTOR)
        super().enterEvent(event)

    def leaveEvent(self, event) -> None:
        if not self.hasFocus():
            self._animate_to(1.0)
        super().leaveEvent(event)

    def focusInEvent(self, event) -> None:
        self._animate_to(GROW_FACTOR)
        super().focusInEvent(event)

    def focusOutEvent(self, event) -> None:
        if not self.underMouse():
            self._animate_to(1.0)
        super().focusOutEvent(event)

    def paintEvent(self, _event) -> None:
        painter = QPainter(self)
        painter.setRenderHints(QPainter.RenderHint.SmoothPixmapTransform | QPainter.RenderHint.Antialiasing)
        width, height = self._picture_size.width() * self._scale, self._picture_size.height() * self._scale
        target = QRectF((self.width() - width) / 2, (self.height() - height) / 2, width, height)
        painter.drawPixmap(target, self._pixmap, QRectF(self._pixmap.rect()))
        if self.hasFocus():
            painter.setPen(QPen(Qt.GlobalColor.black, 2))
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.drawRoundedRect(target.adjusted(-2, -2, 2, 2), 6, 6)

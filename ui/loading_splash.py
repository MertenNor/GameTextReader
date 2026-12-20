"""The loading picture shown while the program starts: the icon, the name, a line saying what is being done and a
progress bar. Drawn here, at the screen's own sharpness, so there is no picture file to look soft on a scaled screen."""
from PySide6.QtCore import QRectF, Qt
from PySide6.QtGui import QColor, QFont, QGuiApplication, QIcon, QPainter, QPixmap
from PySide6.QtWidgets import QApplication, QSplashScreen

from constants import APP_ICON_PATH, APP_TITLE

WIDTH, HEIGHT = 340, 150
ICON_SIZE = 64
BAR_HEIGHT = 8
MARGIN = 24
ACCENT = QColor("#1a5fb4")


class LoadingSplash(QSplashScreen):
    def __init__(self) -> None:
        screen = QGuiApplication.primaryScreen()
        ratio = screen.devicePixelRatio() if screen is not None else 1.0
        canvas = QPixmap(round(WIDTH * ratio), round(HEIGHT * ratio))
        canvas.setDevicePixelRatio(ratio)
        canvas.fill(QColor("#ffffff"))
        painter = QPainter(canvas)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setRenderHint(QPainter.RenderHint.TextAntialiasing)
        painter.setPen(QColor("#b9c7d6"))
        painter.drawRect(QRectF(0.5, 0.5, WIDTH - 1, HEIGHT - 1))
        icon = QIcon(APP_ICON_PATH).pixmap(ICON_SIZE, ICON_SIZE)
        painter.drawPixmap(round((WIDTH - ICON_SIZE) / 2), 14, icon)
        title_font = QFont()
        title_font.setPixelSize(20)
        title_font.setBold(True)
        painter.setFont(title_font)
        painter.setPen(QColor("#111111"))
        painter.drawText(QRectF(0, 80, WIDTH, 26), Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignVCenter, APP_TITLE)
        painter.end()
        super().__init__(canvas)
        self._percent = 0
        self._text = ""

    def set_progress(self, percent: int, text: str) -> None:
        """Shows how far the start has come (0 to 100) and what is happening now, and draws it at once: the start
        keeps the program busy, so nothing else would."""
        self._percent = max(0, min(100, percent))
        self._text = text
        self.repaint()
        QApplication.processEvents()

    def drawContents(self, painter: QPainter) -> None:
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        font = QFont()
        font.setPixelSize(13)
        painter.setFont(font)
        painter.setPen(QColor("#555555"))
        painter.drawText(
            QRectF(MARGIN, 106, WIDTH - 2 * MARGIN, 20), Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignVCenter, self._text
        )
        track = QRectF(MARGIN, 130, WIDTH - 2 * MARGIN, BAR_HEIGHT)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor("#dde5ee"))
        painter.drawRoundedRect(track, BAR_HEIGHT / 2, BAR_HEIGHT / 2)
        painter.setBrush(ACCENT)
        painter.drawRoundedRect(
            QRectF(track.left(), track.top(), track.width() * self._percent / 100, BAR_HEIGHT), BAR_HEIGHT / 2, BAR_HEIGHT / 2
        )

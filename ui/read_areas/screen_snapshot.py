"""Grabs a QPixmap snapshot of the whole virtual desktop, for any full-screen
overlay that wants to freeze what's behind it (AreaSelectorOverlay,
ReadAreasEditorOverlay), plus conversions between QPixmap and PIL images.
It lives in ui/ rather than services/ because it works with Qt-native
QPixmaps for painting, while services stay free of Qt and hand back plain
data. Shared here instead of copy-pasted once a second overlay needed it.
"""
from PIL import Image
from PySide6.QtCore import QPoint, Qt
from PySide6.QtGui import QImage, QPainter, QPixmap

from ui import screens


def qpixmap_to_pil(pixmap: QPixmap) -> Image.Image:
    """Convert a QPixmap (e.g. a crop of a frozen snapshot) to a PIL image,
    the type the OCR/read services take."""
    qimage = pixmap.toImage().convertToFormat(QImage.Format.Format_RGB888)
    return Image.frombuffer(
        "RGB", (qimage.width(), qimage.height()), bytes(qimage.constBits()), "raw", "RGB", qimage.bytesPerLine(), 1
    ).copy()


def pil_to_qpixmap(image: Image.Image) -> QPixmap:
    """The other way round: a PIL image (e.g. a processed snapshot) as a
    QPixmap, for painting."""
    rgb = image.convert("RGB")
    data = rgb.tobytes()
    qimage = QImage(data, rgb.width, rgb.height, rgb.width * 3, QImage.Format.Format_RGB888)
    return QPixmap.fromImage(qimage.copy())


def capture_virtual_desktop_snapshot(size, origin: QPoint) -> QPixmap:
    """size: the QSize to render into (typically the overlay's own full
    virtual-desktop size). origin: that overlay's top-left in global
    coordinates, so each screen's grab lands at the right local offset."""
    pixmap = QPixmap(size)
    # Monitors of different resolutions/positions can leave gaps in the
    # union rect that no screen actually covers; fill first so those show
    # black instead of whatever was in the pixmap's uninitialized memory.
    pixmap.fill(Qt.GlobalColor.black)
    painter = QPainter(pixmap)
    for screen in screens.screens_in_use():
        offset = screen.geometry().topLeft() - origin
        painter.drawPixmap(offset, screen.grabWindow(0))
    painter.end()
    return pixmap

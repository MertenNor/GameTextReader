"""The see-through full-screen window where a read area is drawn with the mouse."""
import sys
from collections.abc import Callable

from PySide6.QtCore import QPoint, QRect, Qt, Signal
from PySide6.QtGui import QColor, QFont, QFontMetrics, QGuiApplication, QMouseEvent, QPainter, QPen, QPixmap
from PIL import Image
from PySide6.QtWidgets import QWidget

from ui import screens
from ui.read_areas.screen_snapshot import capture_virtual_desktop_snapshot, qpixmap_to_pil

if sys.platform == "win32":
    import ctypes

BORDER_WIDTH = 4
BORDER_COLOR = QColor(255, 0, 51)

BANNER_PADDING_X = 12
BANNER_PADDING_TOP = 0
BANNER_PADDING_BOTTOM = 6
BANNER_LINE_SPACING = 3
BANNER_BACKGROUND = QColor(44, 62, 80)
BANNER_TEXT_COLOR = QColor(255, 255, 255)
BANNER_TITLE_FONT = QFont("Segoe UI", 14, QFont.Weight.Bold)
BANNER_LINE_FONT = QFont("Segoe UI", 10)
BANNER_HINT_GAP = "   |   "
# Instruction lines, each a run of (text, is_key) segments; key and
# mouse-button segments get drawn on a key cap so they stand out from the
# surrounding text. Kept to short "action: key" hints, like a game's
# control prompts, rather than full sentences.
BANNER_LINES = (
    (
        ("Drag to select: ", False),
        ("Left-Click", True),
        (BANNER_HINT_GAP + "Cancel / Exit: ", False),
        ("ESC", True),
        (" / ", False),
        ("Right-Click", True),
        (BANNER_HINT_GAP + "Toggle Freeze Screen: ", False),
        ("SPACE", True),
    ),
)
# The banner fades to this opacity while the cursor is within
# BANNER_DIM_MARGIN pixels of it, so it doesn't hide what's underneath
# when selecting near the top of the screen.
BANNER_DIM_OPACITY = 0.5
BANNER_DIM_MARGIN = 40
KEY_CAP_BACKGROUND = QColor(110, 120, 130)
KEY_CAP_PADDING_X = 6
KEY_CAP_PADDING_Y = 2
KEY_CAP_RADIUS = 4

SELECTION_COLOR = QColor("#3399ff")


class AreaSelectorOverlay(QWidget):
    """Full-desktop transparent overlay for dragging out a screen capture
    rectangle.

    Mouse-only by design, the one custom-painted window in this app: it's a
    drag-to-select gesture with nothing for a screen reader to read, so no
    keyboard equivalent is provided beyond Escape to cancel
    (right-click also cancels) and Space to toggle a frozen snapshot behind
    the selection, so a moving game doesn't shift under you mid-drag.
    """

    area_selected = Signal(QRect)
    cancelled = Signal()

    def __init__(self, area_name: str, initial: QRect | None = None) -> None:
        """initial: a spot that is set already (global coordinates). It shows as the selection; pressing to drag a
        new one clears it, and letting go makes the new one the selection."""
        super().__init__()
        self._area_name = area_name

        self.setWindowFlags(
            Qt.WindowType.FramelessWindowHint
            | Qt.WindowType.WindowStaysOnTopHint
            | Qt.WindowType.Tool
        )
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
        self.setCursor(Qt.CursorShape.CrossCursor)
        # A plain QWidget defaults to NoFocus, so without this Escape would
        # never reach keyPressEvent at all - the window could be visually on
        # top yet never actually hold keyboard focus.
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)

        virtual_geometry = QRect()
        for screen in screens.screens_in_use():
            virtual_geometry = virtual_geometry.united(screen.geometry())
        self.setGeometry(virtual_geometry)

        self._origin: QPoint | None = None
        self._current_rect = QRect(initial) if initial is not None and initial.isValid() else QRect()

        self._frozen = False
        self._frozen_pixmap: QPixmap | None = None
        # What's painted while frozen: the snapshot itself, or the snapshot
        # passed through frozen_display_filter (e.g. image processing).
        self._frozen_display: QPixmap | None = None
        self.frozen_display_filter: Callable[[QPixmap], QPixmap] | None = None

        self._banner_rect = QRect()
        self._banner_dimmed = False
        # Needed for the banner dimming: without it, mouseMoveEvent only
        # fires while a button is held.
        self.setMouseTracking(True)

    def showEvent(self, event) -> None:
        super().showEvent(event)
        self.force_activate()

    def force_activate(self) -> None:
        """Steal keyboard focus even when triggered by a global hotkey while
        some other app was focused (a game, typically).

        On Windows, a background process can't just call SetForegroundWindow
        and expect it to work - the OS's foreground-lock silently ignores it
        unless the calling thread just received real input. Faking a harmless
        key press first satisfies that check; this is a long-standing, widely
        used workaround (no extra dependency: ctypes is stdlib). Without it,
        Escape/Space/drag would keep going to whatever app was focused before
        the hotkey was pressed instead of this overlay.
        """
        if sys.platform == "win32":
            user32 = ctypes.windll.user32
            vk_menu = 0x12
            keyeventf_keyup = 0x0002
            user32.keybd_event(vk_menu, 0, 0, 0)
            user32.SetForegroundWindow(int(self.winId()))
            user32.keybd_event(vk_menu, 0, keyeventf_keyup, 0)

        self.raise_()
        self.activateWindow()
        self.setFocus(Qt.FocusReason.OtherFocusReason)

    def mousePressEvent(self, event: QMouseEvent) -> None:
        if event.button() == Qt.MouseButton.RightButton:
            self.close()
            self.cancelled.emit()
        elif event.button() == Qt.MouseButton.LeftButton:
            self._origin = event.globalPosition().toPoint()
            self._current_rect = QRect(self._origin, self._origin)
            self.update()

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        near_banner = self._banner_rect.adjusted(
            -BANNER_DIM_MARGIN, -BANNER_DIM_MARGIN, BANNER_DIM_MARGIN, BANNER_DIM_MARGIN
        ).contains(event.position().toPoint())
        if near_banner != self._banner_dimmed:
            self._banner_dimmed = near_banner
            self.update(self._banner_rect)

        if self._origin is not None:
            self._current_rect = QRect(self._origin, event.globalPosition().toPoint()).normalized()
            self.update()

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        if event.button() != Qt.MouseButton.LeftButton or self._origin is None:
            return

        selected = self._current_rect.normalized()
        self._origin = None
        self.close()

        if selected.width() > 2 and selected.height() > 2:
            self.area_selected.emit(selected)
        else:
            self.cancelled.emit()

    def keyPressEvent(self, event) -> None:
        if event.key() == Qt.Key.Key_Escape:
            self.close()
            self.cancelled.emit()
        elif event.key() == Qt.Key.Key_Space:
            self.set_frozen(not self._frozen)
        else:
            super().keyPressEvent(event)

    def set_frozen(self, frozen: bool) -> None:
        self._frozen = frozen
        self._frozen_pixmap = capture_virtual_desktop_snapshot(self.size(), self.geometry().topLeft()) if frozen else None
        self._frozen_display = self._frozen_pixmap
        if self._frozen_pixmap is not None and self.frozen_display_filter is not None:
            self._frozen_display = self.frozen_display_filter(self._frozen_pixmap)
        self.update()

    def frozen_image(self, rect: QRect) -> Image.Image | None:
        """rect (global coordinates) cut out of the frozen snapshot, as it
        was before any display filter, or None when not frozen."""
        if self._frozen_pixmap is None:
            return None
        local = rect.translated(-self.geometry().topLeft())
        ratio = self._frozen_pixmap.devicePixelRatio()
        device_rect = QRect(
            round(local.x() * ratio), round(local.y() * ratio),
            round(local.width() * ratio), round(local.height() * ratio),
        )
        return qpixmap_to_pil(self._frozen_pixmap.copy(device_rect))

    def paintEvent(self, event) -> None:
        painter = QPainter(self)

        if self._frozen_display is not None:
            painter.drawPixmap(0, 0, self._frozen_display)

        painter.fillRect(self.rect(), QColor(0, 0, 0, 100))

        if not self._current_rect.isNull():
            local_rect = self._current_rect.translated(-self.geometry().topLeft())
            painter.setCompositionMode(QPainter.CompositionMode.CompositionMode_Clear)
            painter.fillRect(local_rect, Qt.GlobalColor.transparent)
            painter.setCompositionMode(QPainter.CompositionMode.CompositionMode_SourceOver)
            if self._frozen_display is not None:
                painter.drawPixmap(local_rect, self._frozen_display, local_rect)
            pen = QPen(SELECTION_COLOR)
            pen.setWidth(2)
            painter.setPen(pen)
            painter.drawRect(local_rect)

        self._draw_banner(painter)
        # Border last, so it stays visible across the top of the banner.
        self._draw_border(painter)

    def _draw_border(self, painter: QPainter) -> None:
        rect = self.rect()
        painter.fillRect(0, 0, rect.width(), BORDER_WIDTH, BORDER_COLOR)
        painter.fillRect(0, rect.height() - BORDER_WIDTH, rect.width(), BORDER_WIDTH, BORDER_COLOR)
        painter.fillRect(0, 0, BORDER_WIDTH, rect.height(), BORDER_COLOR)
        painter.fillRect(rect.width() - BORDER_WIDTH, 0, BORDER_WIDTH, rect.height(), BORDER_COLOR)

    def _home_rect(self) -> QRect:
        """The area of the overlay (its own coordinates) that is the main screen; the first screen in use when the main one is left out."""
        in_use = screens.screens_in_use()
        main = QGuiApplication.primaryScreen()
        screen = main if main in in_use else (in_use[0] if in_use else None)
        if screen is None:
            return self.rect()
        return screen.geometry().translated(-self.geometry().topLeft()).intersected(self.rect())

    def _draw_banner(self, painter: QPainter) -> None:
        title_text = f"Area: {self._area_name}"
        title_metrics = QFontMetrics(BANNER_TITLE_FONT)
        line_metrics = QFontMetrics(BANNER_LINE_FONT)

        line_widths = [
            [line_metrics.horizontalAdvance(text) + (KEY_CAP_PADDING_X * 2 if is_key else 0) for text, is_key in line]
            for line in BANNER_LINES
        ]
        text_width = max(title_metrics.horizontalAdvance(title_text), *(sum(widths) for widths in line_widths))

        title_height = title_metrics.height()
        line_height = line_metrics.height() + KEY_CAP_PADDING_Y * 2
        banner_height = (
            BANNER_PADDING_TOP
            + title_height
            + len(BANNER_LINES) * (BANNER_LINE_SPACING + line_height)
            + BANNER_PADDING_BOTTOM
        )
        banner_width = text_width + BANNER_PADDING_X * 2
        # At the top middle of the main screen (not of the whole desktop, which with several screens can be a place between them), just below
        # the border so the padding isn't hidden under it.
        home = self._home_rect()
        banner_rect = QRect(home.center().x() - banner_width // 2, home.top() + BORDER_WIDTH, banner_width, banner_height)
        self._banner_rect = banner_rect

        painter.save()
        if self._banner_dimmed:
            painter.setOpacity(BANNER_DIM_OPACITY)

        painter.fillRect(banner_rect, BANNER_BACKGROUND)
        painter.setPen(BANNER_TEXT_COLOR)

        y = banner_rect.top() + BANNER_PADDING_TOP
        painter.setFont(BANNER_TITLE_FONT)
        painter.drawText(
            QRect(banner_rect.left(), y, banner_rect.width(), title_height),
            Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop,
            title_text,
        )
        y += title_height

        painter.setFont(BANNER_LINE_FONT)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        for line, widths in zip(BANNER_LINES, line_widths):
            y += BANNER_LINE_SPACING
            x = banner_rect.left() + (banner_rect.width() - sum(widths)) // 2
            for (text, is_key), width in zip(line, widths):
                segment_rect = QRect(x, y, width, line_height)
                if is_key:
                    painter.setPen(Qt.PenStyle.NoPen)
                    painter.setBrush(KEY_CAP_BACKGROUND)
                    painter.drawRoundedRect(segment_rect, KEY_CAP_RADIUS, KEY_CAP_RADIUS)
                    painter.setPen(BANNER_TEXT_COLOR)
                    painter.drawText(segment_rect, Qt.AlignmentFlag.AlignCenter, text)
                else:
                    painter.drawText(segment_rect, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, text)
                x += width
            y += line_height

        painter.restore()

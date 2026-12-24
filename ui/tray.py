"""Minimize to tray: minimizing the main window hides it behind a tray icon."""
from PySide6.QtCore import QEvent, QObject, Qt, QTimer
from PySide6.QtGui import QIcon
from PySide6.QtWidgets import QApplication, QMenu, QSystemTrayIcon

from constants import APP_ICON_PATH, APP_TITLE


class Tray(QObject):
    def __init__(self, window) -> None:
        super().__init__(window)
        self.window = window
        self.icon = QSystemTrayIcon(QIcon(APP_ICON_PATH), self)
        self.icon.setToolTip(APP_TITLE)
        self.menu = QMenu()
        self.menu.addAction("Restore", self.restore)
        self.menu.addAction("Exit", self.leave)
        self.icon.setContextMenu(self.menu)
        self.icon.activated.connect(self.clicked)
        window.installEventFilter(self)

    def eventFilter(self, watched, event) -> bool:
        # Only a minimize made by the person ("spontaneous"): the area pickers minimize the window themselves.
        if (event.type() == QEvent.Type.WindowStateChange and event.spontaneous()
                and self.window.isMinimized() and QSystemTrayIcon.isSystemTrayAvailable()):
            QTimer.singleShot(0, self.hide)
        return False

    def hide(self) -> None:
        # With the window hidden, closing any pop-up would otherwise end the program.
        QApplication.setQuitOnLastWindowClosed(False)
        self.icon.show()
        self.window.hide()

    def restore(self) -> None:
        state = self.window.windowState() & ~Qt.WindowState.WindowMinimized
        self.window.setWindowState(state)  # Keeps a maximized window maximized.
        self.window.show()
        self.window.raise_()
        self.window.activateWindow()
        self.icon.hide()
        QApplication.setQuitOnLastWindowClosed(True)

    def leave(self) -> None:
        self.restore()  # So the question about unsaved changes is seen.
        self.window.close()

    def clicked(self, reason) -> None:
        if reason == QSystemTrayIcon.ActivationReason.Trigger:
            self.restore()

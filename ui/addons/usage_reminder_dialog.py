"""The reminder shown each time the app starts: the online services that are enabled can bill for what goes over their
free amount, so each has a button to its own usage page. Only the enabled services are listed."""
from PySide6.QtCore import QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import QCheckBox, QDialog, QHBoxLayout, QLabel, QPushButton, QVBoxLayout, QWidget

from ui.constants import SECONDARY_TEXT_STYLE, SUCCESS_COLOR

WHY = "<b>Online services can bill you</b> for what goes over their free amount. Check your use on their websites."


class UsageReminderDialog(QDialog):
    def __init__(
        self, enabled: list[tuple[str, str | None, str]], not_enabled: list[str], parent: QWidget | None = None
    ) -> None:
        """enabled: (name, web address of its usage or billing page, the button's words) of each enabled service.
        not_enabled: the names of the others (not shown)."""
        super().__init__(parent)
        self.setWindowTitle("Your Online Services")
        layout = QVBoxLayout(self)
        why = QLabel(WHY, self)
        why.setWordWrap(True)
        why.setMinimumWidth(380)
        layout.addWidget(why)
        for name, url, button_text in enabled:
            row = QHBoxLayout()
            label = QLabel(f'{name}  <span style="color:{SUCCESS_COLOR}; font-weight:bold">Enabled</span>', self)
            row.addWidget(label, 1)
            if url:
                button = QPushButton(button_text, self)
                button.setAccessibleName(f"{button_text.replace(chr(10), ' ')}: {name}")
                button.clicked.connect(lambda _checked=False, url=url: QDesktopServices.openUrl(QUrl(url)))
                row.addWidget(button)
            layout.addLayout(row)
        buttons = QHBoxLayout()
        # In the bottom left corner: ticked, the reminder is turned off (it can be turned on again in Settings).
        self._stop = QCheckBox("Don't show this again", self)
        self._stop.setAccessibleDescription(
            "Turns this reminder off. You can turn it on again in Settings, under Alerts on the Screen")
        self._stop.setStyleSheet(SECONDARY_TEXT_STYLE)
        buttons.addWidget(self._stop)
        buttons.addStretch()
        ok = QPushButton("OK", self)
        ok.setDefault(True)
        ok.clicked.connect(self.accept)
        buttons.addWidget(ok)
        layout.addLayout(buttons)

    @property
    def stop_showing(self) -> bool:
        return self._stop.isChecked()

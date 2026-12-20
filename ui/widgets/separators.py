"""Thin dividing lines and section headings for the settings pages."""
from PySide6.QtWidgets import QFrame, QHBoxLayout, QLabel, QWidget


def build_vertical_separator(parent: QWidget | None = None) -> QFrame:
    separator = QFrame(parent)
    separator.setFrameShape(QFrame.Shape.VLine)
    separator.setFrameShadow(QFrame.Shadow.Sunken)
    return separator


def build_section_header(text: str, parent: QWidget, list_style: bool = False) -> QWidget:
    """A section's title: bold text with a black line running to the right
    of it, used to divide a page into parts. list_style: the bigger title that divides the lists on the Read Areas
    and Automations tabs."""
    header = QWidget(parent)
    row = QHBoxLayout(header)
    row.setContentsMargins(4 if list_style else 0, 0, 4 if list_style else 0, 0)
    row.setSpacing(8)
    label = QLabel(text, header)
    label.setStyleSheet(
        "font-weight: bold; font-size: 16px; color: #000000;" if list_style else "font-weight: bold; color: #000000;"
    )
    row.addWidget(label)
    line = QFrame(header)
    line.setFrameShape(QFrame.Shape.HLine)
    line.setStyleSheet("color: #000000;")
    row.addWidget(line, 1)
    return header

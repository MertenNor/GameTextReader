"""An island: a white rounded card with a bold title, holding one kind of setting or one part of a page. Settings and
Help & Info are made of them."""
from PySide6.QtWidgets import QGroupBox, QHBoxLayout, QLabel, QVBoxLayout, QWidget

OBJECT_NAME = "settingsIsland"
STYLE = (
    f"#{OBJECT_NAME} {{ border: 1px solid #b9c7d6; border-radius: 8px; background-color: #ffffff; margin: 0; padding: 0; }}"
    f"#{OBJECT_NAME}::title {{ height: 0; padding: 0; margin: 0; }}"
)


def build_island(parent: QWidget, title: str, column: QVBoxLayout) -> tuple[QGroupBox, QVBoxLayout]:
    """The island, put at the end of `column`, and the layout to fill it with. The first row of that layout is the title. It is a group box
    (with its name set to the title, and no title drawn by the box itself), so a screen reader says the name of the island when the focus
    enters it, and knows it as a group."""
    frame = QGroupBox(parent)
    frame.setObjectName(OBJECT_NAME)
    frame.setAccessibleName(title)
    frame.setStyleSheet(STYLE)
    box = QVBoxLayout(frame)
    box.setContentsMargins(14, 10, 14, 12)
    box.setSpacing(6)
    heading = QHBoxLayout()
    heading.setSpacing(8)
    title_label = QLabel(title, frame)
    title_label.setStyleSheet("font-weight: bold; font-size: 15px; color: #000000; background: transparent;")
    heading.addWidget(title_label)
    heading.addStretch()
    box.addLayout(heading)
    column.addWidget(frame)
    return frame, box

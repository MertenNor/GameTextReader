"""Small building blocks shared by the settings cards of the Automations tab (a detection area's and a combo's): a
group with a bold title."""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QComboBox, QFrame, QLabel, QPushButton, QVBoxLayout, QWidget

SELECT_TEXT = "Select..."
GROUP_NAME = "autoGroup"
# No box of its own: the card it sits in is the only box.
GROUP_STYLE = f"#{GROUP_NAME} {{ border: none; background: transparent; }}"


def fill_target_combo(
    combo: QComboBox, names: list[str], automation_names: set[str], target: str, missing_suffix: str
) -> None:
    """Fills a list of what can be read or triggered, under two titles that can't be picked: "Read Areas" (the areas)
    and "Automations" (the combos and detection areas). The current target is selected, or added at the end marked
    with missing_suffix if it no longer exists."""
    combo.blockSignals(True)
    combo.clear()
    if not target and names:
        combo.addItem(SELECT_TEXT, "")  # Nothing chosen yet: it says so, instead of showing the first one.
    for title, members in (
        ("Read Areas:", [name for name in names if name not in automation_names]),
        ("Automations:", [name for name in names if name in automation_names]),
    ):
        if not members:
            continue
        combo.addItem(title, None)
        heading = combo.model().item(combo.count() - 1)
        heading.setFlags(Qt.ItemFlag.NoItemFlags)  # A title: it can't be picked.
        font = heading.font()
        font.setBold(True)
        heading.setFont(font)
        for name in members:
            combo.addItem(name, name)
    if target and target not in names:
        combo.addItem(target + missing_suffix, target)
    if not names and not target:
        combo.addItem("No Areas Yet", "")
    index = combo.findData(target)
    if index < 0:
        index = 0
    combo.setCurrentIndex(index)
    combo.blockSignals(False)


def show_switch(button: QPushButton, name: str, what: str, enabled: bool) -> None:
    """The Disable / Enable button at the top right of a card: its words and what a screen reader says for it.
    what is "detection area" or "combo"."""
    verb = "Disable" if enabled else "Enable"
    button.setText(verb)
    button.setAccessibleName(f"{verb} {name}")
    button.setAccessibleDescription(
        f"Turn this {what} off, so it does nothing. Nothing is deleted" if enabled else f"Turn this {what} on again"
    )


def make_group(title: str, parent: QWidget) -> tuple[QFrame, QVBoxLayout]:
    """A group with a bold title, and the column its controls go in."""
    group = QFrame(parent)
    group.setObjectName(GROUP_NAME)
    group.setStyleSheet(GROUP_STYLE)
    column = QVBoxLayout(group)
    column.setContentsMargins(4, 4, 4, 4)  # No box around it now, so little room is needed.
    column.setSpacing(8)
    label = QLabel(title, group)
    label.setStyleSheet("font-weight: bold; font-size: 13px; border: none; background: transparent;")
    column.addWidget(label)
    return group, column

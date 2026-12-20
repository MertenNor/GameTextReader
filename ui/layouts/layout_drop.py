"""Layout files dropped on the program: they are moved into My Layouts, after asking (layouts are opened from the Layouts folder). A legacy
layout is copied instead, so the original stays where the person keeps it."""
import os

from PySide6.QtWidgets import QMessageBox, QWidget

from services.layouts import layout_library_service


def ask_to_move(parent: QWidget, paths: list[str]) -> list[str] | None:
    """Asks whether to move dropped layout files into My Layouts and does it. Returns the files' new paths (the ones already in the
    layouts folder stay where they are), or None when the person said no or nothing could be moved."""
    outside = [path for path in paths if not layout_library_service.is_inside_layouts(path)]
    layouts = [path for path in outside if layout_library_service.is_layout_file(path)]
    if outside and not layouts:
        QMessageBox.information(
            parent, "Not a Layout", (f"{os.path.basename(outside[0])} is not a layout file." if len(outside) == 1 else "These are not layout files.")
        )
        return None
    if layouts:
        names = os.path.basename(layouts[0]) if len(layouts) == 1 else f"{len(layouts)} layouts"
        old = [path for path in layouts if layout_library_service.is_old_layout(path)]
        if len(old) == len(layouts):
            question = f"Copy {names} into My Layouts?\n\nThe file stays where it is. The copy is deleted when you convert it."
        elif old:
            question = (f"Move {names} into My Layouts?\n\nThe files leave the place they are in now. Legacy layouts are copied instead, "
                        "and the copy is deleted when you convert it.")
        else:
            question = f"Move {names} into My Layouts?\n\nThe file leaves the place it is in now. Layouts are opened from the Layouts folder."
        answer = QMessageBox.question(
            parent, "Copy Layout" if len(old) == len(layouts) else "Move Layout", question,
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, QMessageBox.StandardButton.Yes,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return None
    moved = []
    for path in paths:
        if path in layouts:
            try:
                put = layout_library_service.copy_layout if layout_library_service.is_old_layout(path) else layout_library_service.move_layout
                moved.append(put(path, layout_library_service.MY_LAYOUTS_FOLDER))
            except OSError as error:
                QMessageBox.critical(parent, "Move Layout", f"Couldn't move {os.path.basename(path)}:\n{error}")
        elif path not in outside:
            moved.append(path)
    return moved or None

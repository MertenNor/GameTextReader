"""Manage Add-ons: every installed add-on with its picture, version and size, and under each one the parts it has
on this computer (its program, language files, voices ...). Tick what to delete and press Delete Selected. The
dialog only shows and asks; the parts and the deleting are in services/addons/addon_contents.py."""
import logging
import threading

from PySide6.QtCore import QSize, Qt, Signal
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent, QIcon
from PySide6.QtWidgets import (
    QApplication,
    QDialog,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMessageBox,
    QPushButton,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

from services.addons import addon_contents, addon_icons, addon_service
from services.ocr import tesseract_service
from services.translation import online_translators
from ui.constants import DANGER_BUTTON_STYLE, SECONDARY_TEXT_STYLE
from ui.addons import tesseract_uninstall
from ui.widgets.sizes import format_size

NAME, VERSION, SIZE = 0, 1, 2
TESSERACT_ID = "tesseract"
MIN_WIDTH = 380
MAX_HEIGHT = 520
ROW_HEIGHT = 32
RESTART_NOTE = "A few files are in use right now. They are deleted a few seconds after you close the app."
PART_ROLE = Qt.ItemDataRole.UserRole
# What a column is sorted by: the name in lower case, the version, the size in bytes.
SORT_ROLE = Qt.ItemDataRole.UserRole + 1
# Set on the title rows (OCR Engines, Voice Engines ...) that the add-ons are listed under: the order of the title.
TITLE_ROLE = Qt.ItemDataRole.UserRole + 2
# The titles, in the order they show, by the kind of add-on.
TITLES = {
    addon_service.OCR_ENGINE: "OCR Engines",
    addon_service.VOICE_ENGINE: "Voice Engines",
    addon_service.TRANSLATOR: "Translators",
    addon_service.ENGINE: "Shared Engines",
}
# The saved keys of the online services, listed under their own title: (the key, how it is shown, what else stops working
# when it is deleted). A service that has no key saved is not listed. Ollama is left out: what it keeps is a model name.
KEYS_TITLE = "Saved Keys"
SAVED_KEYS = [
    (online_translators.GOOGLE, "Google key", "Google Translate, Google voices and Google Vision"),
    (online_translators.DEEPL, "DeepL key", "DeepL"),
    (online_translators.MICROSOFT, "Microsoft Translator key", "Microsoft Translator"),
    (online_translators.OPENAI, "OpenAI key", "OpenAI translating, voices and Vision"),
    (online_translators.GEMINI, "Gemini key", "Gemini translating and Vision"),
    (online_translators.CLAUDE, "Claude key", "Claude translating and Vision"),
    (online_translators.AZURE_SPEECH, "Microsoft Azure Speech key", "Microsoft Azure voices"),
    (online_translators.ELEVENLABS, "ElevenLabs key", "ElevenLabs voices"),
    (online_translators.AZURE_VISION, "Microsoft Azure Vision key", "Microsoft Azure Vision"),
    (online_translators.OCR_SPACE, "OCR.space key", "OCR.space"),
]


class _Item(QTreeWidgetItem):
    """A row that sorts by SORT_ROLE of the column clicked (so sizes sort as numbers, not as text)."""

    @staticmethod
    def _is_add_on(item: "QTreeWidgetItem") -> bool:
        part = item.data(NAME, PART_ROLE)
        return isinstance(part, addon_contents.Part) and part.key == addon_contents.PROGRAM_KEY

    def __lt__(self, other: "QTreeWidgetItem") -> bool:
        if self.data(NAME, TITLE_ROLE) is not None and other.data(NAME, TITLE_ROLE) is not None:
            return self.data(NAME, TITLE_ROLE) < other.data(NAME, TITLE_ROLE)
        # The add-on itself is always the first row under its name, whichever way the list is sorted.
        mine_is_add_on, theirs_is_add_on = self._is_add_on(self), self._is_add_on(other)
        if mine_is_add_on != theirs_is_add_on and self.treeWidget() is not None:
            descending = self.treeWidget().header().sortIndicatorOrder() == Qt.SortOrder.DescendingOrder
            return mine_is_add_on != descending
        column = self.treeWidget().sortColumn() if self.treeWidget() is not None else NAME
        mine, theirs = self.data(column, SORT_ROLE), other.data(column, SORT_ROLE)
        if mine is None or theirs is None:
            return self.text(column).lower() < other.text(column).lower()
        return mine < theirs


class ManageAddonsDialog(QDialog):
    # Something was deleted (so the pages that show it can look again).
    changed = Signal()
    # Tesseract's own uninstall program was started: the path of the Tesseract being removed.
    tesseract_uninstall_started = Signal(str)
    # A saved key was deleted (so the online services' cards can look again).
    keys_changed = Signal()
    # The add-ons and their parts, and the services that have a key saved, found in the background: a list of
    # (add-on, version, parts) and a list of the keys' ids.
    _loaded = Signal(object, object)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Manage Add-ons")
        self.needs_restart = False
        self._keys_title = None

        layout = QVBoxLayout(self)
        note = QLabel(
            "Check what to delete. An add-on and everything downloaded for it are listed together, and the keys you "
            "saved for online services are last. Press Name, Version or Size to sort.",
            self,
        )
        note.setWordWrap(True)
        note.setStyleSheet(SECONDARY_TEXT_STYLE)
        layout.addWidget(note)

        self._tree = QTreeWidget(self)
        self._tree.setAccessibleName("Installed add-ons and their parts")
        self._tree.setColumnCount(3)
        self._tree.setHeaderLabels(["Name", "Version", "Size"])
        self._tree.setRootIsDecorated(True)
        # A bigger font than the rest, so the list is easy to read.
        font = self._tree.font()
        font.setPointSizeF(font.pointSizeF() * 1.25)
        self._tree.setFont(font)
        self._tree.setIconSize(QSize(24, 24))
        # Each column is as wide as what is in it.
        header = self._tree.header()
        for column in (NAME, VERSION, SIZE):
            header.setSectionResizeMode(column, QHeaderView.ResizeMode.ResizeToContents)
        header.setStretchLastSection(False)
        # Press a column's title to sort by it; press again to turn the order around.
        header.setSectionsClickable(True)
        self._tree.setSortingEnabled(True)
        self._tree.sortByColumn(NAME, Qt.SortOrder.AscendingOrder)
        self._tree.itemChanged.connect(self._on_item_changed)
        layout.addWidget(self._tree, 1)

        self._message = QLabel(self)
        self._message.setWordWrap(True)
        self._message.hide()
        layout.addWidget(self._message)

        buttons = QHBoxLayout()
        self._delete_button = QPushButton("Delete Selected...", self)
        self._delete_button.setStyleSheet(DANGER_BUTTON_STYLE)
        self._delete_button.setEnabled(False)
        self._delete_button.clicked.connect(self._on_delete)
        buttons.addWidget(self._delete_button)
        buttons.addStretch()
        self._summary = QLabel("Counting...", self)
        self._summary.setStyleSheet("font-weight: bold;")
        # How much is ticked, and beside it all the add-ons.
        sizes = QHBoxLayout()
        sizes.setSpacing(24)
        self._selected = QLabel("Selected: 0 B", self)
        self._selected.setStyleSheet("font-weight: bold;")
        sizes.addWidget(self._selected)
        sizes.addWidget(self._summary)
        buttons.addLayout(sizes)
        buttons.addStretch()
        close = QPushButton("Close", self)
        close.setDefault(True)
        close.clicked.connect(self.accept)
        buttons.addWidget(close)
        layout.addLayout(buttons)

        self._loaded.connect(self._fill)
        self._load_in_background()

    def _load_in_background(self) -> None:
        self._summary.setText("Counting...")

        def work() -> None:
            found = []
            for addon in addon_service.sources():
                version = addon_service.installed_version(addon.id)
                if version is None and not addon_contents.has_leftovers(addon.id):
                    continue  # Not installed, and nothing left behind.
                try:
                    parts = addon_contents.parts(addon.id)
                except OSError:
                    logging.getLogger(__name__).exception("Couldn't list what %s has installed", addon.id)
                    parts = []
                found.append((addon, version, parts))
            keys = [engine for engine, _label, _stops in SAVED_KEYS if online_translators.key(engine) is not None]
            self._loaded.emit(found, keys)

        threading.Thread(target=work, daemon=True).start()

    # -- showing -----------------------------------------------------------------------------

    def _fill(self, found: list, keys: list) -> None:
        self._tree.blockSignals(True)
        self._tree.clear()
        total = 0
        titles: dict[str, _Item] = {}
        self._keys_title = None
        for addon, version, parts in found:
            size = sum(part.size for part in parts)
            total += size
            top = _Item([addon.name, version or "Not installed", format_size(size)])
            top.setData(NAME, SORT_ROLE, addon.name.lower())
            top.setData(VERSION, SORT_ROLE, version or "")
            top.setData(SIZE, SORT_ROLE, size)
            top.setFlags(top.flags() | Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsAutoTristate)
            top.setCheckState(NAME, Qt.CheckState.Unchecked)
            path = addon_icons.cached_path(addon.id, addon_service.page_url(addon))
            if path:
                top.setIcon(NAME, QIcon(path))
            top.setData(NAME, PART_ROLE, addon.id)
            for part in parts:
                child = _Item([f"{part.group}: {part.name}", "", format_size(part.size)])
                child.setData(NAME, SORT_ROLE, f"{part.group}: {part.name}".lower())
                child.setData(VERSION, SORT_ROLE, "")
                child.setData(SIZE, SORT_ROLE, part.size)
                child.setFlags(child.flags() | Qt.ItemFlag.ItemIsUserCheckable)
                child.setCheckState(NAME, Qt.CheckState.Unchecked)
                child.setData(NAME, PART_ROLE, part)
                top.addChild(child)
            top.setTextAlignment(SIZE, Qt.AlignmentFlag.AlignRight)
            self._title_for(titles, addon.kind).addChild(top)
        if tesseract_uninstall.can_uninstall():
            # Tesseract is a program on the computer by itself; deleting it runs its own uninstall program.
            top = _Item(["Tesseract", "", ""])
            top.setData(NAME, SORT_ROLE, "tesseract")
            top.setData(VERSION, SORT_ROLE, "")
            top.setData(SIZE, SORT_ROLE, 0)
            top.setFlags(top.flags() | Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsAutoTristate)
            top.setCheckState(NAME, Qt.CheckState.Unchecked)
            path = addon_icons.cached_path("tesseract", tesseract_service.SOURCE_PAGE)
            if path:
                top.setIcon(NAME, QIcon(path))
            top.setData(NAME, PART_ROLE, TESSERACT_ID)
            child = _Item(["The Tesseract program (its own uninstall program runs)", "", ""])
            child.setFlags(child.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            child.setCheckState(NAME, Qt.CheckState.Unchecked)
            child.setData(NAME, PART_ROLE, addon_contents.Part(TESSERACT_ID, "Program", "Tesseract", 0))
            top.addChild(child)
            self._title_for(titles, addon_service.OCR_ENGINE).addChild(top)
        self._fill_keys(keys)
        self._tree.expandAll()
        self._tree.blockSignals(False)
        self._fit_to_contents()
        self._summary.setText(f"All Add-ons: {format_size(total)}" if found else "Nothing installed")
        self._update_delete_button()

    def _fill_keys(self, keys: list) -> None:
        """The saved keys, one row each under their own title (last in the list)."""
        if not keys:
            return
        title = _Item([KEYS_TITLE])
        title.setData(NAME, TITLE_ROLE, len(TITLES) + 1)
        title.setFlags(Qt.ItemFlag.ItemIsEnabled)
        font = title.font(NAME)
        font.setBold(True)
        title.setFont(NAME, font)
        self._tree.addTopLevelItem(title)
        self._keys_title = title
        for engine, label, stops in SAVED_KEYS:
            if engine not in keys:
                continue
            row = _Item([label, "", ""])
            row.setData(NAME, SORT_ROLE, label.lower())
            row.setData(VERSION, SORT_ROLE, "")
            row.setData(SIZE, SORT_ROLE, 0)
            row.setFlags(row.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            row.setCheckState(NAME, Qt.CheckState.Unchecked)
            row.setData(NAME, PART_ROLE, (engine, label, stops))
            title.addChild(row)

    def _title_for(self, titles: dict, kind: str) -> "_Item":
        """The title row an add-on of this kind is listed under (made the first time it is needed)."""
        if kind not in titles:
            order = list(TITLES).index(kind) if kind in TITLES else len(TITLES)
            item = _Item([TITLES.get(kind, "Other")])
            item.setData(NAME, TITLE_ROLE, order)
            item.setFlags(Qt.ItemFlag.ItemIsEnabled)  # Not ticked and not picked: it only names the group.
            font = item.font(NAME)
            font.setBold(True)
            item.setFont(NAME, font)
            self._tree.addTopLevelItem(item)
            titles[kind] = item
        return titles[kind]

    def _add_ons(self) -> list:
        """The add-on rows, from under the title rows."""
        rows = []
        for index in range(self._tree.topLevelItemCount()):
            title = self._tree.topLevelItem(index)
            if title is not self._keys_title:
                rows += [title.child(i) for i in range(title.childCount())]
        return rows

    def _chosen_keys_all(self) -> list:
        return [] if self._keys_title is None else [self._keys_title.child(i) for i in range(self._keys_title.childCount())]

    def _chosen_keys(self) -> list[tuple[str, str, str]]:
        """The (key's id, its name, what stops working) of the saved keys ticked."""
        if self._keys_title is None:
            return []
        rows = [self._keys_title.child(i) for i in range(self._keys_title.childCount())]
        return [row.data(NAME, PART_ROLE) for row in rows if row.checkState(NAME) == Qt.CheckState.Checked]

    def _fit_to_contents(self) -> None:
        """As wide as the columns need, and no taller than the list needs (up to a limit)."""
        width = sum(self._tree.columnWidth(column) for column in (NAME, VERSION, SIZE)) + 60
        rows = self._tree.topLevelItemCount() + len(self._add_ons()) + len(self._chosen_keys_all())
        self.resize(max(width, MIN_WIDTH), min(MAX_HEIGHT, 230 + rows * ROW_HEIGHT))

    def _on_item_changed(self, _item, _column: int) -> None:
        self._update_delete_button()

    def _chosen(self) -> list[tuple[str, addon_contents.Part]]:
        """The (add-on id, part) pairs ticked."""
        chosen = []
        for top in self._add_ons():
            for index in range(top.childCount()):
                child = top.child(index)
                if child.checkState(NAME) == Qt.CheckState.Checked:
                    chosen.append((top.data(NAME, PART_ROLE), child.data(NAME, PART_ROLE)))
        return chosen

    def _update_delete_button(self) -> None:
        chosen = self._chosen()
        self._delete_button.setEnabled(bool(chosen) or bool(self._chosen_keys()))
        self._selected.setText(f"Selected: {format_size(sum(part.size for _, part in chosen))}")

    # -- deleting ------------------------------------------------------------------------------

    def _on_delete(self) -> None:
        chosen, keys = self._chosen(), self._chosen_keys()
        if not chosen and not keys:
            return
        names = "\n".join(f"  {part.group}: {part.name}" for _, part in chosen[:12])
        more = f"\n  ... and {len(chosen) - 12} more" if len(chosen) > 12 else ""
        names += "".join(f"\n  Key: {label}" for _engine, label, _stops in keys)
        warnings = "".join(f"\n\n{part.name}: {part.warning}" for _, part in chosen if part.warning)
        warnings += "".join(f"\n\n{label}: deleting it turns off {stops}." for _engine, label, stops in keys)
        box = QMessageBox(
            QMessageBox.Icon.Question, "Delete Selected", f"Delete these?\n{names}{more}{warnings}", parent=self
        )
        delete = box.addButton("Delete", QMessageBox.ButtonRole.AcceptRole)
        cancel = box.addButton(QMessageBox.StandardButton.Cancel)
        box.setDefaultButton(cancel)
        box.exec()
        if box.clickedButton() is not delete:
            return
        self._run_delete(chosen, keys)

    def _run_delete(self, chosen: list, keys: list) -> None:
        self._delete_button.setEnabled(False)
        self._tree.setFocus()
        if any(addon_id == TESSERACT_ID for addon_id, _ in chosen):
            exe = tesseract_uninstall.ask_and_start(self)
            if exe:
                self.tesseract_uninstall_started.emit(exe)
            chosen = [pair for pair in chosen if pair[0] != TESSERACT_ID]
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        failed = ""
        try:
            # The add-on's own program last: what was downloaded for it goes first.
            for addon_id, part in sorted(chosen, key=lambda pair: pair[1].key == addon_contents.PROGRAM_KEY):
                try:
                    if not addon_contents.delete(addon_id, part.key):
                        self.needs_restart = True
                except OSError as error:
                    failed = str(error)
                    break
            for engine, _label, _stops in keys:
                try:
                    online_translators.remove_key(engine)
                except OSError as error:
                    failed = str(error)
                    break
            if keys:
                self.keys_changed.emit()
        finally:
            QApplication.restoreOverrideCursor()
        text = failed or (RESTART_NOTE if self.needs_restart else "Deleted.")
        self._message.setText(text)
        self._message.setStyleSheet("color: #a12323;" if failed else SECONDARY_TEXT_STYLE)
        self._message.show()
        QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, text))
        self.changed.emit()
        self._load_in_background()

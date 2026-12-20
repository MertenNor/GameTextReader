"""The Submit a Layout window: pick a layout, name it and say what it reads, check the screen size it
was made for, and send it in. The form is at the left; at the right is the layout's side panel as the Layout Browser will show
it, changing as the form does. Sending writes the layout and these details into one text file and opens GitHub's new-issue page,
where that file is dragged in (a page can't take a file from an address). The packing is in
services/layouts/layout_catalog_service.py."""
import html
import json
import logging
import os
import re
import threading
from datetime import date

from PySide6.QtCore import QEvent, Qt, QTimer, QUrl
from PySide6.QtGui import QDesktopServices, QGuiApplication, QIntValidator, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QRadioButton,
    QScrollArea,
    QVBoxLayout,
    QWidget,
)

from constants import APP_DOCUMENTS_DIR
from services.layouts import content_filter, description_markup, layout_catalog_service, submission_draft_service
from services.system import reveal_service
from services.layouts.leave_out_service import LeaveOut, leave_out
from ui.constants import DANGER_BUTTON_STYLE, ERROR_TEXT_STYLE, SECONDARY_TEXT_STYLE
from ui.widgets.choice_row import ChoiceRow
from ui.layouts.description_editor import DescriptionEditor, ShortEditor
from ui.layouts.preview_tabs import PreviewTabs
from ui.layouts.share_parts import SharePartsPanel

DRAFT_PREFIX = "draft:"  # What the data of a draft in the layout list starts with (the rest is its path).
NOTE = (
    "Sending a layout needs a <b>free GitHub account</b>: it opens a GitHub page for you to finish on. Your <b>GitHub name</b> is "
    "shown on the layout as its <b>maker</b>. <b>Everything that is ticked is sent</b>, including the <b>Text Replacement rules</b> "
    "and <b>what the Detection Areas look for</b>, so <b>look through it first</b>. Every layout is <b>checked by hand</b> before it is published, and it "
    "shows in the Layout Browser when that is done. Names and descriptions with <b>bad words</b> are not accepted."
)
PREVIEW_DELAY_MS = 250  # The preview waits for a pause in typing before it is drawn again.


class SubmitLayoutDialog(QDialog):
    def __init__(self, parent: QWidget | None, layout_folder: str, current_layout: str | None, hotkey_service=None) -> None:
        """hotkey_service: what listens for the key pressed by Insert Hotkey (none: the button is not there)."""
        super().__init__(parent)
        self._hotkey_service = hotkey_service
        self.setWindowTitle("Submit a Layout")
        # A window of its own that the app can be used next to. It only holds back hotkeys while it is the one in front.
        self.setWindowFlags(Qt.WindowType.Window)
        self.setProperty("hotkeys_pause_only_in_front", True)
        available = QGuiApplication.primaryScreen().availableGeometry()
        self.resize(min(1260, available.width() - 40), min(780, available.height() - 40))
        self._folder = layout_folder
        self._draft_path: str | None = None  # The draft that is open, when one is.
        self._stamp = 0.0  # When the layout file was last changed, as it was read.
        self._baseline: dict = {}
        self._asking = False  # The question about a layout that was saved again is open.
        self._copy: dict | None = None  # The layout a draft kept, when the draft is open with it (see _open_draft).
        self._copy_stamp = 0.0  # When the layout file was last changed, as it was when that copy was made.
        self._last_layout_index = 0  # The layout that was picked last (the draft list goes back to it when a draft is not opened).
        # The red circle before the name of each field that must be filled in, by the field it belongs to.
        self._marks: dict[QWidget, QLabel] = {}
        outer = QVBoxLayout(self)
        columns = QHBoxLayout()
        columns.setSpacing(12)
        outer.addLayout(columns, 1)

        # The form is in a scroll area, so a short window still reaches all of it.
        scroll = QScrollArea(self)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setMinimumWidth(540)
        left = QWidget()
        scroll.setWidget(left)
        left_column = QVBoxLayout(left)
        left_column.setContentsMargins(0, 0, 8, 0)
        form = QFormLayout()
        left_column.addLayout(form)
        columns.addWidget(scroll, 5)

        row = QHBoxLayout()
        self._file = QComboBox(self)
        self._file.setAccessibleName("Layout to send")
        self._file.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self._file.setMinimumContentsLength(18)
        self._fill_files(current_layout)
        self._file.currentIndexChanged.connect(self._on_file_changed)
        row.addWidget(self._file, 1)
        browse = QPushButton("Browse...", self)
        browse.setAccessibleDescription("Pick a layout file from somewhere else")
        browse.clicked.connect(self._browse)
        row.addWidget(browse)
        form.addRow(self._required("Layout:", self._file), row)

        self._name = QLineEdit(self)
        self._name.setPlaceholderText("What this layout is called")
        self._name.setAccessibleName("Layout name")
        form.addRow(self._required("Name:", self._name), self._name)

        # What it is for: the browser can show one kind at a time, so every layout says which.
        self._category = ChoiceRow(list(layout_catalog_service.CATEGORIES), "What the layout is for", self)
        form.addRow(self._required("It Is for:", self._category), self._category)

        # The version is a number only. A new version of a layout the same person shared before replaces it.
        version_row = QHBoxLayout()
        self._version = QLineEdit(self)
        self._version.setValidator(QIntValidator(1, 9999, self))
        self._version.setMaximumWidth(70)
        self._version.setAccessibleName("Version number")
        version_row.addWidget(self._version)
        version_row.addStretch()
        form.addRow(self._required("Version:", self._version), version_row)

        # Whether it is new, an update of one's own, or an update of someone else's (then which one, so the reviewer knows).
        kinds = QWidget(self)
        kinds_column = QVBoxLayout(kinds)
        kinds_column.setContentsMargins(0, 0, 0, 0)
        kinds_column.setSpacing(2)
        self._kind_new = QRadioButton("A new layout", kinds)
        self._kind_mine = QRadioButton("An update of a layout I shared before", kinds)
        self._kind_other = QRadioButton("An update of someone else's layout:", kinds)
        self._kind_new.setChecked(True)
        for button in (self._kind_new, self._kind_mine, self._kind_other):
            kinds_column.addWidget(button)
            button.clicked.connect(lambda *_args: setattr(self, "_kind_picked", True))
        self._original = QComboBox(kinds)
        self._original.setAccessibleName("Which layout this updates")
        self._original.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self._original.setMinimumContentsLength(24)
        self._original.setEnabled(False)
        kinds_column.addWidget(self._original)
        self._kind_picked = False  # The person chose one of the three, so it is not changed for them.
        self._original_list: list | None = None  # The shared layouts, once they are read.
        self._fetched: list = []  # What the reading thread puts its answer in.
        self._fetch_timer = QTimer(self)
        self._fetch_timer.setInterval(200)
        self._fetch_timer.timeout.connect(self._on_fetch_tick)
        self._fill_originals("")
        kinds_label = self._required("This Is:", self._original)
        for label in kinds_label.findChildren(QLabel):
            label.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignTop)
        form.addRow(kinds_label, kinds)

        self._description_editor = DescriptionEditor(hotkey_service, self)
        self._description = self._description_editor.edit  # The box itself.
        self._insert_hotkey = self._description_editor.insert_hotkey_button
        # The name is level with the box, under the tools that belong to it.
        description_name = self._required("Description:", self._description)
        description_name.layout().setContentsMargins(0, self._description_editor.toolbar_height() + 6, 0, 0)
        for label in description_name.findChildren(QLabel):
            label.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignTop)
        form.addRow(description_name, self._description_editor)
        # What changed in this version: only when it is an update, and then only shown in the layout's Changelog.
        self._changelog_editor = DescriptionEditor(hotkey_service, self)
        self._changelog = self._changelog_editor.edit
        self._changelog.setAccessibleName("What changed")
        self._changelog.setPlaceholderText("Write here what is new or changed in this version. It shows in the layout's Changelog.")
        changelog_name = self._required("What Changed:", self._changelog)
        changelog_name.layout().setContentsMargins(0, self._changelog_editor.toolbar_height() + 6, 0, 0)
        for label in changelog_name.findChildren(QLabel):
            label.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignTop)
        form.addRow(changelog_name, self._changelog_editor)
        self._changelog_name = changelog_name
        self._form = form
        self._kind_new.toggled.connect(lambda new: self._show_changelog(not new))
        self._kind_other.toggled.connect(self._on_other_toggled)
        self._original.currentIndexChanged.connect(lambda *_args: self._mark(self._original, False))
        self._show_changelog(False)
        # A line or two for the tile in the Layout Browser.
        self._short_editor = ShortEditor(self)
        self._short = self._short_editor.edit
        form.addRow(self._required("Short Description:", self._short), self._short_editor)
        # A word to the person who looks at the submission. It is not part of the layout and never shown in the app.
        self._reviewer_note = QPlainTextEdit(self)
        self._reviewer_note.setAccessibleName("Note to the reviewer, optional")
        self._reviewer_note.setPlaceholderText("Only for the reviewer. Visible on GitHub, not shown to people who download the layout.")
        self._reviewer_note.setFixedHeight(64)
        form.addRow("Note to the Reviewer (optional):", self._reviewer_note)
        self._form = form

        # Everything in the layout, one part after the other, each with a tick: what is unticked is not sent.
        heading = QLabel("What to send", self)
        heading.setStyleSheet("font-weight: bold; margin-top: 6px;")
        self._parts = SharePartsPanel(self)
        parts_box = QWidget(self)
        parts_column = QVBoxLayout(parts_box)
        parts_column.setContentsMargins(0, 0, 0, 0)
        parts_column.setSpacing(2)
        parts_column.addWidget(heading)
        hint = QLabel("Untick what should not be sent. The layout itself is not changed.", parts_box)
        hint.setStyleSheet(SECONDARY_TEXT_STYLE)
        parts_column.addWidget(hint)
        # About the keys of the hotkeys: they are sent by the place of the key on the keyboard.
        key_note = QLabel("<b>Note:</b> Hotkeys are translated to the user's keyboard, no matter its language.", parts_box)
        key_note.setTextFormat(Qt.TextFormat.RichText)
        key_note.setWordWrap(True)
        key_note.setStyleSheet(SECONDARY_TEXT_STYLE + " font-size: 11px; margin-bottom: 4px;")
        parts_column.addWidget(key_note)
        parts_column.addWidget(self._parts)
        form.addRow(parts_box)
        for field, signal in (
            (self._file, self._file.currentIndexChanged), (self._name, self._name.textChanged),
            (self._category, self._category.changed), (self._version, self._version.textChanged),
            (self._description, self._description.textChanged), (self._short, self._short.textChanged),
            (self._changelog, self._changelog.textChanged),
        ):
            signal.connect(lambda *_args, field=field: self._mark(field, False))

        # The screen the layout is for is worked out from the layout itself (see _worked_out_screen), so it is only said here.
        self._screen_info: dict = {}
        left_column.addStretch()

        # The right side: the layout as the Layout Browser will show it (Page and Tile).
        right = QVBoxLayout()
        title = QLabel("How it will look in the Layout Browser", self)
        title.setStyleSheet("font-weight: bold;")
        right.addWidget(title)
        self._preview_tabs = PreviewTabs(self)
        self._preview = self._preview_tabs.panel
        right.addWidget(self._preview_tabs, 1)
        columns.addLayout(right, 6)
        self._preview_timer = QTimer(self)
        self._preview_timer.setSingleShot(True)
        self._preview_timer.setInterval(PREVIEW_DELAY_MS)
        self._preview_timer.timeout.connect(self._refresh_preview)
        self._description_editor.trimmed.connect(self._preview_timer.start)
        self._short_editor.trimmed.connect(self._preview_timer.start)
        for signal in (
            self._name.textChanged, self._category.changed, self._version.textChanged,
            self._description.textChanged, self._short.textChanged, self._parts.changed,
        ):
            signal.connect(lambda *_args: self._preview_timer.start())

        # Only there when a draft is open: it takes that draft away (after asking).
        draft_row = QHBoxLayout()
        self._save_draft = QPushButton("Save Draft", self)
        self._save_draft.setAccessibleDescription("Keep what is written here as a draft, to finish later. Ctrl and S do the same")
        self._save_draft.setToolTip("Save Draft (Ctrl+S)")
        self._save_draft.clicked.connect(self._on_save_draft)
        # Ctrl+S does the same as the button, anywhere in this window.
        QShortcut(QKeySequence.StandardKey.Save, self, activated=self._on_save_draft)
        draft_row.addWidget(self._save_draft)
        self._delete_draft = QPushButton("Delete Draft", self)
        self._delete_draft.setStyleSheet(DANGER_BUTTON_STYLE)
        self._delete_draft.setAccessibleDescription("Delete the draft that is open, after asking")
        self._delete_draft.clicked.connect(self._on_delete_draft)
        self._delete_draft.hide()
        draft_row.addWidget(self._delete_draft)
        draft_row.addStretch()
        outer.addLayout(draft_row)

        note = QLabel(NOTE, self)
        note.setTextFormat(Qt.TextFormat.RichText)
        note.setWordWrap(True)
        note.setStyleSheet(SECONDARY_TEXT_STYLE)
        outer.addWidget(note)
        self._status = QLabel("", self)
        self._status.setWordWrap(True)
        self._status.setStyleSheet(ERROR_TEXT_STYLE)
        outer.addWidget(self._status)

        buttons = QHBoxLayout()
        buttons.addStretch()
        self._submit = QPushButton("Submit...", self)
        self._submit.setDefault(True)
        self._submit.setAccessibleDescription("Write the layout into a text file and open the GitHub page to send it")
        self._submit.clicked.connect(self._on_submit)
        buttons.addWidget(self._submit)
        cancel = QPushButton("Cancel", self)
        cancel.clicked.connect(self.reject)
        buttons.addWidget(cancel)
        outer.addLayout(buttons)
        self._on_file_changed()
        self._baseline = self._state()

    def _required(self, text: str, field: QWidget, tick: QCheckBox | None = None, mark: bool = True) -> QWidget:
        """The name of a field that must be filled in, with a place before it for a red circle."""
        box = QWidget(self)
        row = QHBoxLayout(box)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(4)
        row.addStretch()
        dot = QLabel("", box)
        dot.setFixedWidth(14)
        dot.setStyleSheet("color: #c62828; font-size: 14px; background: transparent;")
        row.addWidget(dot)
        if tick is not None:
            row.addWidget(tick)
        row.addWidget(QLabel(text, box))
        if mark:
            self._marks[field] = dot
        return box

    def _mark(self, field: QWidget, missing: bool) -> None:
        """Puts a red circle before a field's name, or takes it away."""
        if field in self._marks:
            self._marks[field].setText("●" if missing else "")

    # -- the layout choice -----------------------------------------------------------------------------

    def _fill_files(self, current: str | None) -> None:
        paths = []
        try:
            paths = sorted(os.path.join(self._folder, name) for name in os.listdir(self._folder) if name.lower().endswith(".json"))
        except OSError:
            logging.getLogger(__name__).debug("Couldn't list the layout folder", exc_info=True)
        if current and current not in paths:
            paths.append(current)
        for path in paths:
            self._file.addItem(os.path.basename(path), path)
        # The drafts come after the layouts, under a title that can't be picked.
        drafts = submission_draft_service.list_drafts()
        if drafts:
            self._file.addItem("Drafts")
            self._file.model().item(self._file.count() - 1).setEnabled(False)
            for path, title in drafts:
                self._file.addItem(f"    {title}", DRAFT_PREFIX + path)
        if current:
            self._file.setCurrentIndex(max(self._file.findData(current), 0))

    def _browse(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Pick a Layout", self._folder, "Layouts (*.json)")
        if path:
            index = self._file.findData(path)
            if index < 0:
                self._file.addItem(os.path.basename(path), path)
                index = self._file.count() - 1
            self._file.setCurrentIndex(index)

    def _layout_data(self) -> dict | None:
        """The layout the window works from: the copy a draft kept (when the draft is open with it), else the file that is picked."""
        if self._copy is not None:
            return self._copy
        path = self._file.currentData()
        if not path:
            return None
        try:
            with open(path, encoding="utf-8") as handle:
                data = json.load(handle)
        except (OSError, ValueError):
            return None
        return data if isinstance(data, dict) and data.get("format") == "gametextreader-pyside" else None

    def _on_file_changed(self, *_args, keep_draft: bool = False) -> None:
        """Shows the picked layout in the preview, and fills in the screen it says it was made for. A draft that is picked is opened."""
        picked = self._file.currentData()
        if isinstance(picked, str) and picked.startswith(DRAFT_PREFIX):
            self._open_draft(picked[len(DRAFT_PREFIX):])
            return
        self._last_layout_index = self._file.currentIndex()
        if not keep_draft:
            self._set_draft(None)
            self._copy = None
        self._say("")
        try:
            self._stamp = os.path.getmtime(picked) if picked else 0.0
        except OSError:
            self._stamp = 0.0
        data = self._layout_data()
        if self._file.currentData() and not self._name.text().strip():
            self._name.setText(os.path.splitext(os.path.basename(self._file.currentData()))[0])
        if not keep_draft:
            self._suggest_kind()
        self._apply_layout(data)

    def _apply_layout(self, data: dict | None, keep: bool = False) -> None:
        """Shows what the layout holds: the parts that can be sent, the screen, the start of the description and the preview. keep:
        the layout was read again: a part that was unticked stays unticked, and a part that is new is ticked."""
        self._parts.set_layout(data, keep)
        self._worked_out_screen(data)
        self._refresh_preview()

    # -- what it is: new, or an update ------------------------------------------------------------------------

    def _suggest_kind(self) -> None:
        """A layout that was downloaded is most likely an update of that one, so that is picked, unless the person chose already."""
        if self._kind_picked:
            return
        path = self._file.currentData()
        origin = layout_catalog_service.origin_of(path) if path else None
        if origin and origin.get("id"):
            self._fill_originals(str(origin["id"]), f"{origin.get('name', '')} by {origin.get('maker', '')}")
            self._kind_other.setChecked(True)
        else:
            self._kind_new.setChecked(True)
            self._fill_originals("")

    def _fill_originals(self, wanted: str, words: str = "") -> None:
        """The list to choose the original from, with `wanted` (an id) picked. `words`: its name, for when it is not in the list."""
        if wanted and not words:
            words = wanted
        self._original.blockSignals(True)
        self._original.clear()
        self._original.addItem("Choose which one", "")
        for entry in sorted(self._original_list or [], key=lambda item: item.name.lower()):
            self._original.addItem(f"{entry.name} by {entry.maker}", entry.id)
        if wanted and self._original.findData(wanted) < 0:
            self._original.addItem(words, wanted)
        self._original.setCurrentIndex(max(self._original.findData(wanted), 0))
        self._original.blockSignals(False)

    def _on_other_toggled(self, chosen: bool) -> None:
        self._original.setEnabled(chosen)
        if not chosen:
            self._mark(self._original, False)
        elif self._original_list is None and not self._fetch_timer.isActive():
            self._original.setItemText(0, "Getting the list...")
            fetched = self._fetched = []

            def fetch() -> None:  # Holds nothing of this window, which may be gone when the answer comes.
                try:
                    fetched.append(layout_catalog_service.load_index())
                except OSError:
                    fetched.append(None)

            threading.Thread(target=fetch, daemon=True).start()
            self._fetch_timer.start()

    def _on_fetch_tick(self) -> None:
        if not self._fetched:
            return
        self._fetch_timer.stop()
        found = self._fetched[0]
        wanted = str(self._original.currentData() or "")
        words = self._original.currentText()
        if found is None:
            self._original.setItemText(0, "Couldn't get the list. Pick this option again to retry")
            return
        self._original_list = found
        self._fill_originals(wanted, words if wanted else "")

    # -- drafts and closing -----------------------------------------------------------------------------------

    def _say(self, text: str, error: bool = True) -> None:
        """The line above the buttons: red for what is wrong, plain for what was done."""
        self._status.setText(text)
        self._status.setStyleSheet(ERROR_TEXT_STYLE if error else SECONDARY_TEXT_STYLE)

    def _state(self) -> dict:
        """What is typed and ticked now, as saved in a draft."""
        return {
            "layout": self._file.currentData() if not str(self._file.currentData() or "").startswith(DRAFT_PREFIX) else "",
            "name": self._name.text(), "short": self._short.toPlainText(), "category": self._category.currentData(),
            "version": self._version.text(), "is_update": not self._kind_new.isChecked(), "someone_elses": self._kind_other.isChecked(),
            "original": str(self._original.currentData() or "") if self._kind_other.isChecked() else "", "description": self._description.toPlainText(),
            "changelog": self._changelog.toPlainText(), "reviewer_note": self._reviewer_note.toPlainText(), "leave": self._parts.leave().to_dict(),
        }

    def _show_changelog(self, shown: bool) -> None:
        """The box for what changed is there only when the layout is marked as an update."""
        self._form.setRowVisible(self._changelog_editor, bool(shown))

    def _set_draft(self, path: str | None) -> None:
        self._draft_path = path
        self._delete_draft.setVisible(path is not None)

    def _open_draft(self, path: str) -> None:
        """Opens a draft from the list: its layout is picked, and what was typed is put back."""
        fields = submission_draft_service.load_draft(path)
        if fields is None:
            self._say("This draft can't be opened.")
            self._rebuild_files(None)
            return
        layout = str(fields.get("layout") or "")
        index = self._file.findData(layout)
        if index < 0 and layout and os.path.isfile(layout):
            self._file.insertItem(0, os.path.basename(layout), layout)
            index = 0
        use_copy = False
        kept = fields.get("layout_copy") if isinstance(fields.get("layout_copy"), dict) else None
        if not self._layout_still_the_same(fields, layout, submission_draft_service.saved_at(path)):
            box = QMessageBox(self)
            box.setWindowTitle("The Layout Was Saved Again")
            box.setIcon(QMessageBox.Icon.Question)
            box.setText("This layout was saved again after you made this draft.")
            stays = "Your name, description, short description, type and version stay as you wrote them either way."
            if kept is not None:
                box.setInformativeText(
                    "The draft has its own copy of the layout, as it was.\n\n"
                    "Open Old Draft: you go on with the draft and that copy. The layout file is not touched.\n\n"
                    "Apply New Layout Changes to Draft: the draft's copy is replaced by the layout as it is now. What it holds (the areas, "
                    "automations, Text Rules and so on) is read again: a part it has now is ticked, and a part it no longer has is gone from "
                    "the list. What you unticked stays unticked.\n\n" + stays)
                old_one = box.addButton("Open Old Draft", QMessageBox.ButtonRole.AcceptRole)
                new_one = box.addButton("Apply New Layout Changes to Draft", QMessageBox.ButtonRole.AcceptRole)
            else:
                # A draft from before drafts kept a copy: how the layout was is not kept, so there is only the layout as it is now.
                box.setInformativeText(
                    "This draft was saved before drafts kept their own copy of the layout, so how the layout was is not kept: the draft opens "
                    "with the layout as it is now. What it holds (the areas, automations, Text Rules and so on) is read again: a part it has "
                    "now is ticked, and a part it no longer has is gone from the list. What you unticked stays unticked.\n\n" + stays +
                    "\n\nSave the draft again, and from then on it keeps its own copy.")
                old_one = None
                new_one = box.addButton("Open Draft With the New Layout", QMessageBox.ButtonRole.AcceptRole)
            cancel = box.addButton("Cancel", QMessageBox.ButtonRole.RejectRole)
            box.setDefaultButton(old_one or new_one)
            box.setEscapeButton(cancel)
            box.exec()
            chosen = box.clickedButton()
            if chosen is cancel or chosen is None:
                # Back to what was picked before: the draft is not opened.
                self._file.blockSignals(True)
                self._file.setCurrentIndex(max(self._last_layout_index, 0))
                self._file.blockSignals(False)
                return
            use_copy = chosen is old_one
        elif kept is not None and not (layout and os.path.isfile(layout)):
            use_copy = True  # The layout file is gone: the draft still has its copy.
        if use_copy:
            self._copy, self._copy_stamp = kept, float(fields.get("layout_stamp") or 0.0)
        else:
            self._copy = None
        self._file.blockSignals(True)
        self._file.setCurrentIndex(max(index, 0))
        self._file.blockSignals(False)
        self._on_file_changed(keep_draft=True)
        self._set_draft(path)
        self._name.setText(str(fields.get("name") or ""))
        for button in self._category._buttons:
            button.setChecked(button.text() == fields.get("category"))
        self._version.setText(str(fields.get("version") or ""))
        self._kind_picked = True  # The draft says what it is.
        original = str(fields.get("original") or "")
        self._fill_originals(original)
        kind = self._kind_new if not fields.get("is_update") else self._kind_other if fields.get("someone_elses") else self._kind_mine
        kind.setChecked(True)
        self._description.setPlainText(str(fields.get("description") or ""))
        self._changelog.setPlainText(str(fields.get("changelog") or ""))
        self._reviewer_note.setPlainText(str(fields.get("reviewer_note") or ""))
        self._short.setPlainText(str(fields.get("short") or ""))
        self._parts.set_leave(LeaveOut.from_dict(fields.get("leave")))
        if self._copy is not None and not (layout and os.path.isfile(layout) and abs(os.path.getmtime(layout) - self._copy_stamp) < 1.0):
            self._say("This draft works on its own copy of the layout, as it was when the draft was saved.", error=False)
        elif index < 0:
            self._say("The layout of this draft is not where it was. Pick it with Browse.")
        self._baseline = self._state()
        self._refresh_preview()

    def _layout_still_the_same(self, fields: dict, layout: str, saved_at: float | None) -> bool:
        """Whether the layout file is as it was when the draft was saved. The draft notes when the layout file was last changed; one made
        before that was noted is compared by the time it was saved: a layout changed after that is not the same."""
        if not layout:
            return True
        try:
            changed = os.path.getmtime(layout)
            noted = fields.get("layout_stamp")
            if noted:
                return abs(changed - float(noted)) < 1.0
            return saved_at is None or changed <= saved_at + 1.0
        except (OSError, TypeError, ValueError):
            return True

    def _rebuild_files(self, current: str | None) -> None:
        """Fills the list of layouts and drafts again (after a draft was saved or deleted), keeping the layout picked."""
        self._file.blockSignals(True)
        self._file.clear()
        self._fill_files(current)
        self._file.blockSignals(False)

    def _on_save_draft(self) -> None:
        """Keeps what is written as a draft (a new one, or the open one written over). It can be unfinished. A draft that has this
        name already is only written over after asking."""
        target = self._draft_path
        taken = submission_draft_service.find_draft_named(self._name.text(), exclude=self._draft_path)
        if taken is not None:
            box = QMessageBox(self)
            box.setWindowTitle("Replace Draft?")
            box.setIcon(QMessageBox.Icon.Warning)
            box.setText(f"There is a draft named \"{self._name.text().strip()}\" already. Replace it?")
            box.setInformativeText("The draft that is there now is lost. To keep both, press Cancel and give this one another name.")
            replace = box.addButton("Replace Draft", QMessageBox.ButtonRole.DestructiveRole)
            cancel = box.addButton("Cancel", QMessageBox.ButtonRole.RejectRole)
            box.setDefaultButton(cancel)
            box.setEscapeButton(cancel)
            box.exec()
            if box.clickedButton() is not replace:
                return
            target = taken
        try:
            path = submission_draft_service.save_draft(
                {**self._state(), "layout_stamp": self._copy_stamp if self._copy is not None else self._stamp, "layout_copy": self._layout_data()}, target)
            if target is not None and self._draft_path is not None and self._draft_path != target:
                submission_draft_service.delete_draft(self._draft_path)  # It moved into the draft it replaced: there is one.
        except OSError as error:
            logging.getLogger(__name__).warning("Couldn't save the draft", exc_info=True)
            self._say(f"Couldn't save the draft: {error}")
            return
        self._rebuild_files(self._file.currentData() if not str(self._file.currentData() or "").startswith(DRAFT_PREFIX) else None)
        self._set_draft(path)
        self._baseline = self._state()
        self._say("Draft saved. It is in the list of layouts, under Drafts.", error=False)

    def _on_delete_draft(self) -> None:
        if self._draft_path is None:
            return
        box = QMessageBox(self)
        box.setWindowTitle("Delete Draft")
        box.setIcon(QMessageBox.Icon.Warning)
        box.setText("Delete this draft?")
        box.setInformativeText("It can't be brought back. The layout itself is not touched.")
        delete = box.addButton("Delete Draft", QMessageBox.ButtonRole.DestructiveRole)
        box.addButton("Cancel", QMessageBox.ButtonRole.RejectRole)
        box.exec()
        if box.clickedButton() is not delete:
            return
        if submission_draft_service.delete_draft(self._draft_path):
            self._set_draft(None)
            self._rebuild_files(self._file.currentData())
            self._say("Draft deleted.", error=False)
        else:
            self._say("Couldn't delete the draft.")

    def reject(self) -> None:
        """Closing with changes that were not sent or kept asks first: keep them as a draft, throw them away, or go back."""
        if self._state() != self._baseline:
            box = QMessageBox(self)
            box.setWindowTitle("Save as Draft?")
            box.setIcon(QMessageBox.Icon.Question)
            box.setText("Save what you wrote as a draft?")
            box.setInformativeText("A draft is kept in the list of layouts, under Drafts, and you can finish it later.")
            save = box.addButton("Save Draft", QMessageBox.ButtonRole.AcceptRole)
            box.addButton("Don't Save", QMessageBox.ButtonRole.DestructiveRole)
            cancel = box.addButton("Cancel", QMessageBox.ButtonRole.RejectRole)
            box.setDefaultButton(save)
            box.setEscapeButton(cancel)
            box.exec()
            chosen = box.clickedButton()
            if chosen is cancel or chosen is None:
                return
            if chosen is save:
                self._on_save_draft()
                if self._state() != self._baseline:
                    return  # It could not be saved: stay, with the reason shown.
        super().reject()

    def changeEvent(self, event) -> None:
        """Coming back to the window: when the layout was saved again while it was away, asks to read it again."""
        super().changeEvent(event)
        if event.type() == QEvent.Type.ActivationChange and self.isActiveWindow() and not self._asking:
            picked = self._file.currentData()
            try:
                changed = bool(picked) and not str(picked).startswith(DRAFT_PREFIX) and os.path.getmtime(picked) != self._stamp
            except OSError:
                changed = False
            if changed and self._copy is None:
                self._asking = True
                QTimer.singleShot(0, self._ask_to_reload)

    def _ask_to_reload(self) -> None:
        """The layout file is not as it was when it was read. Asks whether to read it again. Only what the layout holds is read again
        (its parts, its screen, the preview): nothing that was typed or ticked is changed, except that a part the layout has now is
        let in and ticked, and one it no longer has is greyed out."""
        try:
            picked = self._file.currentData()
            try:
                stamp = os.path.getmtime(picked)
            except (OSError, TypeError):
                return
            self._stamp = stamp  # Asked once for each time it was saved.
            box = QMessageBox(self)
            box.setWindowTitle("Layout Changed")
            box.setIcon(QMessageBox.Icon.Question)
            box.setText("This layout was saved again. Read it again?")
            box.setInformativeText("What you wrote here stays. Only what the layout holds is updated, like its Text Rules, Translation or the program it starts with.")
            reload_button = box.addButton("Read Again", QMessageBox.ButtonRole.AcceptRole)
            box.addButton("Not Now", QMessageBox.ButtonRole.RejectRole)
            box.setDefaultButton(reload_button)
            box.exec()
            if box.clickedButton() is reload_button:
                self._apply_layout(self._layout_data(), keep=True)
        finally:
            self._asking = False

    def _worked_out_screen(self, data: dict | None) -> None:
        """Works out which screen the layout is for from the layout and this computer's screens. It is shown in the preview ("Made for")."""
        if data is None:
            self._screen_info = {}
            return
        from ui.screens import rects_in_use

        # Only the screens that are in use count (the ones left out in Settings, Ignore Screens, are not looked at).
        main = QGuiApplication.primaryScreen().geometry()
        rects = [(rect.x(), rect.y(), rect.width(), rect.height()) for rect in rects_in_use()]
        self._screen_info = layout_catalog_service.screen_of(data, rects, (main.width(), main.height()))

    # -- the preview -----------------------------------------------------------------------------------------

    def _leave(self) -> LeaveOut:
        """What the ticks leave out of what is sent."""
        return self._parts.leave()

    def _screen(self) -> dict:
        return dict(self._screen_info)

    def _refresh_preview(self) -> None:
        """Draws the side panel again from what the form says now."""
        self._preview_timer.stop()
        data = self._layout_data()
        if data is None:
            self._preview_tabs.show_nothing("Pick a layout to see how it will look.")
            return
        try:
            layout = leave_out(data, self._leave())
            layout["screen"] = self._screen()
            try:
                size = len(json.dumps(self._copy).encode("utf-8")) if self._copy is not None else os.path.getsize(self._file.currentData())
            except OSError:
                size = 0
            category = self._category.currentData() or "Other"
            details = {
                "name": self._name.text().strip() or "Name of the layout", "game": self._name.text().strip(), "category": category,
                "version": int(self._version.text() or 1), "description": self._description.toPlainText(),
                "short_description": self._short.toPlainText(),
            }
            raw = layout_catalog_service.make_entry(
                details, layout, "you", "layouts/preview.json", "0" * 64, 0, str(date.today()), "preview", size=size)
            entry = layout_catalog_service.parse_entry(raw)
        except (ValueError, OSError, KeyError, TypeError):
            logging.getLogger(__name__).debug("Couldn't draw the preview", exc_info=True)
            self._preview_tabs.say("The preview can't be drawn for this layout.")
            return
        if entry is None:
            return
        self._preview_tabs.show_entry(entry)

    # -- sending ---------------------------------------------------------------------------------------------

    @staticmethod
    def _submission_path(name: str) -> str:
        """Where the file to send is saved, named by itself after the layout with "Submission" at the end ("My Layout Submission.txt"),
        in a folder for them. One that is there already is not written over: it gets a number."""
        folder = os.path.join(APP_DOCUMENTS_DIR, "Submissions")
        os.makedirs(folder, exist_ok=True)
        safe = re.sub(r"[^\w\- ]+", "", name).strip() or "Layout"
        path, number = os.path.join(folder, f"{safe} Submission.txt"), 1
        while os.path.exists(path):
            number += 1
            path = os.path.join(folder, f"{safe} Submission ({number}).txt")
        return path

    def _on_submit(self) -> None:
        name = self._name.text().strip()
        # What is sent leaves out the lines to write over that were not written over, and a title with nothing under it.
        description = description_markup.without_unfilled(self._description.toPlainText()).strip()
        short = layout_catalog_service.fit_short(self._short.toPlainText())
        update_now = not self._kind_new.isChecked()
        someone_elses = self._kind_other.isChecked()
        replaces_id = str(self._original.currentData() or "") if someone_elses else ""
        changelog = description_markup.without_unfilled(self._changelog.toPlainText()).strip() if update_now else ""
        leave = self._leave()
        # What is missing, in the order it is on the page. Each gets a red circle before its name.
        missing = [
            field for field, is_missing in (
                (self._file, self._layout_data() is None),
                (self._name, not name),
                (self._category, not self._category.currentData()),
                (self._version, not self._version.hasAcceptableInput()),
                (self._original, someone_elses and not replaces_id),
                (self._description, not description),
                (self._changelog, update_now and not changelog),
                (self._short, not short),
            ) if is_missing
        ]
        for field in self._marks:
            self._mark(field, field in missing)
            field.setAccessibleDescription("Needs to be filled in" if field in missing else "")
        if missing:
            self._say(
                "Write a description: only the lines that were there from the start are left, and they are not sent."
                if missing == [self._description] and self._description.toPlainText().strip()
                else "Fill in what has a red circle before its name.")
            missing[0].setFocus()
            return
        self._say("")
        # Bad words in what was typed are not accepted.
        found = [
            (label, words) for label, text in (
                ("Name", name), ("Description", description), ("Short description", short), ("What changed", changelog), ("Note to the reviewer", self._reviewer_note.toPlainText()),
            ) if (words := content_filter.find_bad_words(text))
        ]
        if found:
            lines = "\n".join(f"  {label}: {', '.join(words)}" for label, words in found)
            QMessageBox.warning(
                self,
                "Please Change These Words",
                f"These words can't be used in a layout that is shared:\n\n{lines}\n\nChange them and press Submit again.",
            )
            return
        screen = self._screen()
        version, update = int(self._version.text()), update_now
        pack_path = self._submission_path(name)
        try:
            layout_catalog_service.make_submission(
                self._file.currentData(), pack_path, name, name, self._category.currentData(), version, update,
                description, screen, leave=leave, short_description=short, layout_data=self._copy, changelog=changelog,
                replaces_id=replaces_id, reviewer_note=self._reviewer_note.toPlainText(),
            )
        except (OSError, ValueError) as error:
            logging.warning("Couldn't pack the layout: %s", error)
            self._say(f"Couldn't make the file: {error}")
            return
        url = layout_catalog_service.submission_url(name, name, self._category.currentData(), version, update, screen, someone_elses=someone_elses)
        SubmissionGuide(self, pack_path, url).exec()
        self.accept()


class SubmissionGuide(QDialog):
    """The last step: the file is ready, and these are the steps to finish on GitHub, in plain words. Steps 1 and 2 have their button
    beside them. The GitHub page is opened from here, when the person is ready, and this window stays on top of it so the steps can
    still be read next to the page."""

    def __init__(self, parent: QWidget | None, pack_path: str, submission_url: str) -> None:
        super().__init__(parent)
        self.setWindowTitle("Finish on GitHub")
        self.setWindowFlag(Qt.WindowType.WindowStaysOnTopHint, True)
        self.resize(500, 300)
        layout = QVBoxLayout(self)
        layout.setSpacing(10)
        heading = QLabel("Your file is ready. Now send it in:", self)
        heading.setStyleSheet("font-weight: bold; font-size: 14px;")
        layout.addWidget(heading)

        show = QPushButton("Show File in Explorer", self)
        show.setAccessibleDescription("Open the folder that has the file to send, with the file picked")
        # The folder opens with the file picked (highlighted), where the computer can do that; else the folder is just opened.
        show.clicked.connect(
            lambda: reveal_service.reveal(pack_path) or QDesktopServices.openUrl(QUrl.fromLocalFile(os.path.dirname(pack_path))))
        create = QPushButton("Create GitHub Submission", self)
        create.setAccessibleDescription("Open the GitHub page where the layout is sent, in your web browser")
        create.clicked.connect(lambda: QDesktopServices.openUrl(QUrl(submission_url)))
        name = html.escape(os.path.basename(pack_path))
        for number, words, button in (
            (1, f"Find your file on your computer. It is called <b>{name}</b>.", show),
            (2, "Open the GitHub page. Sign in to GitHub if it asks.", create),
            (3, "Drag your file into the <b>Layout file</b> box on that page.", None),
            (4, "Press the green <b>Create</b> button at the bottom of the page. (On some pages it says <b>Submit new issue</b>.)", None),
        ):
            row = QHBoxLayout()
            row.setSpacing(10)
            label = QLabel(f"<b>{number}.</b>&nbsp; {words}", self)
            label.setTextFormat(Qt.TextFormat.RichText)
            label.setWordWrap(True)
            row.addWidget(label, 1)
            if button is not None:
                row.addWidget(button, 0, Qt.AlignmentFlag.AlignTop)
            layout.addLayout(row)
        review = QLabel(
            "<b>It is checked by hand first.</b> Your layout is published, and shows in the Layout Browser, when that is done. "
            "That can take a little while.", self)
        review.setTextFormat(Qt.TextFormat.RichText)
        review.setWordWrap(True)
        layout.addWidget(review)
        layout.addStretch()

        buttons = QHBoxLayout()
        buttons.addStretch()
        done = QPushButton("Done", self)
        done.clicked.connect(self.accept)
        buttons.addWidget(done)
        layout.addLayout(buttons)
        show.setFocus()

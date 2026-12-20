"""The window for updating (or going back to another version of) a layout you changed: every item that is different (each Read Area,
combo, Detection Area, text rule and filter setting), the new version's and yours side by side, one of the two picked for each. The
work is in services/layouts/layout_update_merge_service.py; this only shows it and says what was picked."""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QButtonGroup, QDialog, QDialogButtonBox, QFrame, QGridLayout, QHBoxLayout, QLabel, QPushButton, QRadioButton, QScrollArea, QVBoxLayout,
    QWidget,
)

from services.layouts import layout_update_merge_service as merge
from ui.constants import SECONDARY_TEXT_STYLE
from ui.hotkeys.hotkey_button import HotkeyCaps, format_hotkey
from ui.layouts.layout_areas_table import UNSET_HOTKEY_STYLE

MERGE, REPLACE = "merge", "replace"
BY_YOU_STYLE = "background-color: #e6f0ff; color: #1f4f9e; border-radius: 8px; padding: 0 6px; font-size: 10px; font-weight: bold;"


class UpdateMergeDialog(QDialog):
    def __init__(self, parent: QWidget, plan: merge.Plan) -> None:
        super().__init__(parent)
        self._plan = plan
        self._picks = {(item.group, item.key): item.default for item in plan.items}
        self._radios: dict[tuple[str, str], dict[str, QRadioButton]] = {}
        self.action = ""  # MERGE or REPLACE when the window is closed with one of those buttons.
        going_back = plan.new_version < plan.old_version
        self.setWindowTitle(f"{'Go Back' if going_back else 'Update'}: {plan.name}")
        self.resize(1040, 680)
        outer = QVBoxLayout(self)

        title = QLabel(
            f"{'Replace version' if going_back else 'Update from version'} {plan.old_version} {'with' if going_back else 'to'} version {plan.new_version}", self)
        title.setStyleSheet("font-size: 15px; font-weight: bold;")
        outer.addWidget(title)
        words = QLabel(
            "You changed this layout. Only what is different is listed. Pick the new version's or yours for each item; the rest comes from the "
            "new version. Nothing changes until you press Merge.", self)
        words.setWordWrap(True)
        words.setStyleSheet(SECONDARY_TEXT_STYLE)
        outer.addWidget(words)

        quick = QHBoxLayout()
        take_new = QPushButton("Pick All New", self)
        take_new.setAccessibleDescription("Pick the new version's side for every item")
        take_new.setAutoDefault(False)
        take_new.clicked.connect(lambda: self._pick_all(merge.NEW))
        keep_mine = QPushButton("Pick All Yours", self)
        keep_mine.setAccessibleDescription("Pick your side for every item")
        keep_mine.setAutoDefault(False)
        keep_mine.clicked.connect(lambda: self._pick_all(merge.MINE))
        quick.addWidget(take_new)
        quick.addWidget(keep_mine)
        quick.addStretch()
        outer.addLayout(quick)

        scroll = QScrollArea(self)
        scroll.setWidgetResizable(True)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        body = QWidget(scroll)
        grid = QGridLayout(body)
        grid.setHorizontalSpacing(18)
        grid.setVerticalSpacing(6)
        grid.setColumnStretch(0, 2)
        for column in (1, 2, 3):
            grid.setColumnStretch(column, 3)
        new_head = QLabel(f"{'Version' if going_back else 'New: version'} {plan.new_version}", body)
        mine_head = QLabel(f"Yours (version {plan.old_version})", body)
        both_head = QLabel("Both: yours on top of the new", body)
        both_head.setAccessibleDescription("Keeps what you changed and takes the other changes of the new version, setting by setting")
        for column, head in ((1, new_head), (2, mine_head), (3, both_head)):
            head.setStyleSheet("font-weight: bold;")
            head.setWordWrap(True)
            grid.addWidget(head, 0, column)
        row = 1
        for group in (merge.AREAS, merge.COMBOS, merge.DETECTIONS, merge.RULES, merge.FILTERS):
            items = [item for item in plan.items if item.group == group]
            if not items:
                continue
            row = self._add_group(grid, body, row, group, items)
        grid.setRowStretch(row, 1)
        scroll.setWidget(body)
        outer.addWidget(scroll, 1)

        self._problems = QLabel("", self)
        self._problems.setWordWrap(True)
        self._problems.setStyleSheet("background-color: #fff4dc; color: #5c3a00; border: 1px solid #e0a526; border-radius: 5px; padding: 6px 8px;")
        outer.addWidget(self._problems)

        buttons = QDialogButtonBox(self)
        cancel = buttons.addButton(QDialogButtonBox.StandardButton.Cancel)
        replace = buttons.addButton("Replace Without Merging", QDialogButtonBox.ButtonRole.ActionRole)
        replace.setAccessibleDescription("Puts the version in as it is, and your changes to this layout are lost")
        replace.setAutoDefault(False)
        self._merge = buttons.addButton("Merge", QDialogButtonBox.ButtonRole.AcceptRole)
        self._merge.setAutoDefault(False)
        cancel.setDefault(True)
        cancel.clicked.connect(self.reject)
        replace.clicked.connect(lambda: self._finish(REPLACE))
        self._merge.clicked.connect(lambda: self._finish(MERGE))
        outer.addWidget(buttons)
        self._check()

    def picks(self) -> dict[tuple[str, str], str]:
        return dict(self._picks)

    def _finish(self, action: str) -> None:
        self.action = action
        self.accept()

    # -- the rows ------------------------------------------------------------------------------------------------------------

    def _add_group(self, grid: QGridLayout, body: QWidget, row: int, group: str, items: list[merge.Item]) -> int:
        head = QLabel(merge.GROUP_TITLES[group], body)
        head.setStyleSheet("font-weight: bold; font-size: 13px; padding-top: 10px;")
        grid.addWidget(head, row, 0, 1, 2)
        same = self._plan.same.get(group, 0)
        if same:
            note = QLabel(f"{same} the same in both, not listed", body)
            note.setStyleSheet(SECONDARY_TEXT_STYLE + " padding-top: 10px;")
            grid.addWidget(note, row, 2)
        row += 1
        for item in items:
            line = QFrame(body)
            line.setFrameShape(QFrame.Shape.HLine)
            line.setStyleSheet("color: #dde1e6;")
            grid.addWidget(line, row, 0, 1, 4)
            row += 1
            grid.addWidget(self._name_cell(item, body), row, 0, Qt.AlignmentFlag.AlignTop)
            group_buttons = QButtonGroup(self)
            self._radios[(item.group, item.key)] = {}
            for column, side in ((1, merge.NEW), (2, merge.MINE), (3, merge.BOTH)):
                if side == merge.BOTH and item.combined is None:
                    continue  # Nothing to put together for this one.
                grid.addWidget(self._side_cell(item, side, body, group_buttons), row, column, Qt.AlignmentFlag.AlignTop)
            row += 1
        return row

    def _name_cell(self, item: merge.Item, parent: QWidget) -> QWidget:
        cell = QWidget(parent)
        column = QVBoxLayout(cell)
        column.setContentsMargins(0, 0, 0, 0)
        column.setSpacing(2)
        name = QLabel(item.title, cell)
        name.setTextFormat(Qt.TextFormat.PlainText)
        name.setWordWrap(True)
        name.setStyleSheet("font-weight: bold;")
        column.addWidget(name)
        if item.changed:
            different = QLabel(f"Different: {item.changed}", cell)
            different.setStyleSheet(SECONDARY_TEXT_STYLE + " font-size: 11px;")
            column.addWidget(different)
        if item.by_you:
            chip = QLabel("Renamed and changed by you" if item.renamed else "Changed by you", cell)
            chip.setStyleSheet(BY_YOU_STYLE)
            chip.setFixedHeight(17)
            column.addWidget(chip, 0, Qt.AlignmentFlag.AlignLeft)
        column.addStretch()
        return cell

    def _side_cell(self, item: merge.Item, side: str, parent: QWidget, group: QButtonGroup) -> QWidget:
        cell = QWidget(parent)
        column = QVBoxLayout(cell)
        column.setContentsMargins(0, 0, 0, 0)
        column.setSpacing(3)
        piece = {merge.NEW: item.new, merge.MINE: item.mine, merge.BOTH: item.combined}[side]
        has = piece is not None
        words = {merge.NEW: item.new_words, merge.MINE: item.mine_words, merge.BOTH: item.combined_words}[side] if has else "Not there (leave it out)"
        if has and isinstance(piece, dict) and piece.get("name") and item.group in (merge.AREAS, merge.COMBOS, merge.DETECTIONS):
            words = f"{piece['name']}: {words}" if item.renamed else words  # A renamed one says which name it has on this side.
        hotkey = {merge.NEW: item.new_hotkey, merge.MINE: item.mine_hotkey, merge.BOTH: item.combined_hotkey}[side]
        radio = QRadioButton("", cell)  # The words are next to it, so they can wrap.
        side_words = {merge.NEW: "new version", merge.MINE: "yours", merge.BOTH: "both, yours on top of the new version"}[side]
        spoken = f"{item.title}, {side_words}: {words}"
        if has and item.wants_hotkey:
            spoken += f", hotkey {format_hotkey(hotkey, {}) if hotkey else 'not set'}"
        radio.setAccessibleName(spoken)
        radio.setChecked(self._picks[(item.group, item.key)] == side)
        radio.toggled.connect(lambda on, key=(item.group, item.key), side=side: on and self._pick(key, side))
        group.addButton(radio)
        self._radios[(item.group, item.key)][side] = radio
        line = QHBoxLayout()
        line.setSpacing(0)
        line.addWidget(radio, 0, Qt.AlignmentFlag.AlignTop)
        text = QLabel(words, cell)
        text.setTextFormat(Qt.TextFormat.PlainText)
        text.setWordWrap(True)
        text.setMinimumWidth(60)
        text.mousePressEvent = lambda _event, button=radio: button.click()  # Pressing the words picks it too.
        line.addWidget(text, 1)
        column.addLayout(line)
        if has and item.wants_hotkey:
            holder = QHBoxLayout()
            holder.setContentsMargins(22, 0, 0, 0)
            if hotkey:
                holder.addWidget(HotkeyCaps(hotkey, cell))
            else:
                unset = QLabel("Hotkey not set", cell)
                unset.setStyleSheet(UNSET_HOTKEY_STYLE)
                holder.addWidget(unset)
            holder.addStretch()
            column.addLayout(holder)
        return cell

    # -- picking -------------------------------------------------------------------------------------------------------------

    def _pick(self, key: tuple[str, str], side: str) -> None:
        self._picks[key] = side
        self._check()

    def _pick_all(self, side: str) -> None:
        for key, radios in self._radios.items():
            radios[side].setChecked(True)

    def _check(self) -> None:
        found = merge.problems(self._plan, self._picks)
        self._problems.setText("\n".join(
            ["This would not work after the merge:", *(f"• {line}" for line in found), "Pick the other side for them, or merge anyway."]))
        self._problems.setVisible(bool(found))
        self._merge.setText("Merge Anyway" if found else "Merge")
        self._merge.setAccessibleDescription(self._problems.text())

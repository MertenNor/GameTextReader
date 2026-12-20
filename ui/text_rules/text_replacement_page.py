"""The Text Replacement page: rules that rewrite recognized text before
it's spoken (e.g. "lvl" read as "Level"). Plain rules are edited right in
the list; regex rules, and rules written by an AI chat, get their own
windows."""
from PySide6.QtCore import QEvent, QModelIndex, QRect, Qt, Signal
from PySide6.QtGui import QBrush, QColor, QFont, QKeySequence, QPalette, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QDialog,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMessageBox,
    QPushButton,
    QStyle,
    QStyledItemDelegate,
    QStyleOptionViewItem,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from services.automation.text_replacement_service import CHANGE_NUMBER, ReplacementRule, TextReplacements, add_new_rules, rule_error
from services.speech.tts_service import TtsService
from ui.text_rules.ai_rules_dialog import AiRulesDialog
from ui.text_rules.changes_rule_dialog import ChangesRuleDialog
from ui.constants import DANGER_BUTTON_STYLE, ERROR_TEXT_STYLE, TABLE_HEADER_STYLE
from ui.widgets.separators import build_section_header
from ui.text_rules.regex_rule_dialog import RegexRuleDialog, other_rules_marking

INVALID_RULE_BACKGROUND = "#f8d0d0"
AI_BUTTON_NAME = "Add Rule With Help From AI"
TOP_ROW_BUTTON_HEIGHT = 30
AI_BUTTON_STYLE = (
    "QPushButton { background-color: #e3f0fb; border: 1px solid #5b9bd5; border-radius: 3px; padding: 0 10px; }"
    "QPushButton:hover { background-color: #cce4f7; }"
    "QPushButton:pressed { background-color: #b3d7f2; }"
)
# What the button that starts picking rules to delete says (the same as in Read Areas).
SELECT_LABEL = "Select..."
NUMBER_COLUMN_WIDTH = 36
EMPTY_RULES_TEXT = (
    "No rules yet. Use the Add buttons above to make one."
)

_COLUMN_NUMBER, _COLUMN_FIND, _COLUMN_REPLACE, _COLUMN_CASE, _COLUMN_KIND, _COLUMN_DELETE = range(6)

_EMPTY_HINTS = {
    _COLUMN_FIND: "Type the word or phrase to find...",
    _COLUMN_REPLACE: "Type what to read it as...",
}


class _RuleCellDelegate(QStyledItemDelegate):
    """Draws a grey hint in an empty Detected Text / Will Be Read As cell
    (only drawn, never stored as text), and the Case Sensitive checkbox in
    the middle of its cell instead of at the left edge."""

    def paint(self, painter, option: QStyleOptionViewItem, index: QModelIndex) -> None:
        if index.column() == _COLUMN_CASE:
            self._paint_centered_checkbox(painter, option, index)
            return
        super().paint(painter, option, index)
        hint = _EMPTY_HINTS.get(index.column())
        if hint is None or index.data(Qt.ItemDataRole.DisplayRole):
            return
        painter.save()
        painter.setPen(QColor("#8a8a8a"))
        painter.drawText(option.rect.adjusted(6, 0, -4, 0), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, hint)
        painter.restore()

    def _paint_centered_checkbox(self, painter, option: QStyleOptionViewItem, index: QModelIndex) -> None:
        cell = QStyleOptionViewItem(option)
        self.initStyleOption(cell, index)
        checked = cell.checkState == Qt.CheckState.Checked
        style = cell.widget.style() if cell.widget is not None else QApplication.style()

        # The cell's own background and selection highlight, without its
        # usual left-aligned checkbox.
        cell.features &= ~QStyleOptionViewItem.ViewItemFeature.HasCheckIndicator
        cell.text = ""
        style.drawControl(QStyle.ControlElement.CE_ItemViewItem, cell, painter, cell.widget)

        indicator = QStyleOptionViewItem(cell)
        size = style.pixelMetric(QStyle.PixelMetric.PM_IndicatorWidth, None, cell.widget)
        indicator.rect = QRect(0, 0, size, size)
        indicator.rect.moveCenter(option.rect.center())
        indicator.state &= ~(QStyle.StateFlag.State_On | QStyle.StateFlag.State_Off)
        indicator.state |= QStyle.StateFlag.State_On if checked else QStyle.StateFlag.State_Off
        style.drawPrimitive(QStyle.PrimitiveElement.PE_IndicatorItemViewItemCheck, indicator, painter, cell.widget)

    def editorEvent(self, event, model, option: QStyleOptionViewItem, index: QModelIndex) -> bool:
        # A click anywhere in the Case Sensitive cell toggles it, since the
        # box isn't where Qt expects it (the left edge) anymore. Space still
        # toggles it from the keyboard through the default handling.
        if index.column() == _COLUMN_CASE and event.type() in (
            QEvent.Type.MouseButtonPress,
            QEvent.Type.MouseButtonRelease,
            QEvent.Type.MouseButtonDblClick,
        ):
            if event.type() == QEvent.Type.MouseButtonRelease and event.button() == Qt.MouseButton.LeftButton:
                checked = Qt.CheckState(index.data(Qt.ItemDataRole.CheckStateRole)) == Qt.CheckState.Checked
                new_state = Qt.CheckState.Unchecked if checked else Qt.CheckState.Checked
                model.setData(index, new_state, Qt.ItemDataRole.CheckStateRole)
            return True
        return super().editorEvent(event, model, option, index)


class TextReplacementPage(QWidget):
    # A rule or the on/off switch changed (the layout now has unsaved changes).
    layout_changed = Signal()

    def __init__(
        self,
        text_replacements: TextReplacements,
        tts_service: TtsService,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.text_replacements = text_replacements
        self.tts_service = tts_service

        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 20, 20, 20)
        layout.setSpacing(12)

        layout.addWidget(build_section_header("Text Automation", self, list_style=True))
        # The switch for every rule at once: off, no rule changes any text, and nothing is deleted.
        self._enabled_box = QCheckBox("Use Text Replacement", self)
        self._enabled_box.setChecked(text_replacements.enabled)
        self._enabled_box.setAccessibleDescription(
            "Turn this off and no rule changes any text. The rules stay in the list, and nothing is deleted"
        )
        self._enabled_box.toggled.connect(self._on_enabled_toggled)
        layout.addWidget(self._enabled_box)
        actions = QHBoxLayout()
        actions.setSpacing(8)
        add_label = QLabel("Add Rule:", self)
        add_label.setStyleSheet("font-weight: bold;")
        actions.addWidget(add_label)
        self._add_button = QPushButton("Text Replacement", self)
        # Read as "Add Text Replacement" by a screen reader, matching how the
        # row reads on screen ("Add Rule:" then the buttons).
        self._add_button.setAccessibleName("Add Text Replacement")
        self._add_button.setAccessibleDescription(
            "Add a text rule that swaps one word or phrase for another, then double-click its cells to fill it in"
        )
        self._add_button.clicked.connect(self._on_add_rule)
        actions.addWidget(self._add_button)

        self._add_regex_button = QPushButton("Pattern (Regex)", self)
        self._add_regex_button.setAccessibleName("Add Pattern (Regex)")
        self._add_regex_button.setAccessibleDescription(
            "Open a window to make a pattern rule for text that changes, like numbers, with presets and a test"
        )
        self._add_regex_button.clicked.connect(self._on_add_regex_rule)
        actions.addWidget(self._add_regex_button)

        self._add_changes_button = QPushButton("Word / Number Changes", self)
        self._add_changes_button.setAccessibleName("Add Word or Number Changes")
        self._add_changes_button.setAccessibleDescription(
            "Open a window to make a rule that says when a number went up or down, or the text changed, since the last scan"
        )
        self._add_changes_button.clicked.connect(self._on_add_changes_rule)
        actions.addWidget(self._add_changes_button)

        actions.addStretch()

        # Select... shows a Delete column on the right with a box for every rule, like Read Areas does; then it deletes
        # the rules that are checked. Delete All deletes every rule at once.
        self._delete_mode = False
        # Only while picking rules, to the left of the button that deletes the ticked ones.
        self._delete_all_button = QPushButton("Delete All", self)
        self._delete_all_button.setStyleSheet(DANGER_BUTTON_STYLE)
        self._delete_all_button.setAccessibleDescription("Delete every rule")
        self._delete_all_button.clicked.connect(self._on_delete_all)
        self._delete_all_button.hide()
        actions.addWidget(self._delete_all_button)
        self._delete_button = QPushButton(SELECT_LABEL, self)
        self._delete_button.setAccessibleDescription(
            "Pick rules in the list to delete them. Check the ones to delete, then press this again"
        )
        self._delete_button.clicked.connect(self._on_delete_rule)
        actions.addWidget(self._delete_button)
        self._cancel_delete_button = QPushButton("Cancel", self)
        self._cancel_delete_button.setAccessibleDescription("Stop picking rules to delete, without deleting any")
        self._cancel_delete_button.clicked.connect(lambda: self._set_delete_mode(False))
        self._cancel_delete_button.hide()
        actions.addWidget(self._cancel_delete_button)

        layout.addLayout(actions)
        # Every button in the row the same height, so it lines up neatly.
        for index in range(actions.count()):
            widget = actions.itemAt(index).widget()
            if isinstance(widget, QPushButton):
                widget.setFixedHeight(TOP_ROW_BUTTON_HEIGHT)

        layout.addWidget(self._build_table(), 1)

        self._error_label = QLabel(self)
        self._error_label.setStyleSheet(ERROR_TEXT_STYLE)
        self._error_label.setWordWrap(True)
        # Hidden while empty, so it doesn't leave a gap under the list.
        self._error_label.hide()
        layout.addWidget(self._error_label)

        bottom = QHBoxLayout()
        # At the bottom left, so the row of Add buttons above stays short.
        self._add_ai_button = QPushButton(AI_BUTTON_NAME, self)
        # Light blue so it stands out as the easy way to make rules.
        self._add_ai_button.setStyleSheet(AI_BUTTON_STYLE)
        self._add_ai_button.setFixedHeight(TOP_ROW_BUTTON_HEIGHT)
        self._add_ai_button.setAccessibleDescription(
            "Open a window to have an AI chat write rules for you, then paste its answer back in"
        )
        self._add_ai_button.clicked.connect(self._on_add_with_ai)
        bottom.addWidget(self._add_ai_button)
        bottom.addStretch()
        layout.addLayout(bottom)

        # Esc leaves delete mode without deleting anything.
        escape = QShortcut(QKeySequence(Qt.Key.Key_Escape), self)
        escape.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
        escape.activated.connect(lambda: self._set_delete_mode(False) if self._delete_mode else None)

        self.first_focus_widget = self._add_button
        # App-wide, so a click anywhere (not just on this page's own widgets) can deselect the selected rule, but only
        # while this page is showing (see showEvent and hideEvent): a filter on the whole app is run for every event.
        self._reload_table()

    # -- building ---------------------------------------------------------

    def _build_table(self) -> QTableWidget:
        self._table = QTableWidget(0, 6, self)
        self._table.setTabKeyNavigation(False)  # Tab leaves the table (the arrow keys move inside it); it does not walk every cell.
        self._table.setHorizontalHeaderLabels(["#", "Detected Text", "Will Be Read As", "Case Sensitive", "Rule Type", "Delete"])
        self._table.setAccessibleName("Text replacement rules")
        self._table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        # Typing only goes into a cell after you double-click it (or press
        # F2 on it) yourself - never just because a rule is selected.
        self._table.setEditTriggers(
            QAbstractItemView.EditTrigger.DoubleClicked | QAbstractItemView.EditTrigger.EditKeyPressed
        )
        self._table.setItemDelegate(_RuleCellDelegate(self._table))
        self._table.verticalHeader().hide()
        # The selected rule stays blue after clicking a button (by default it
        # fades to almost invisible once the list loses focus, which made it
        # look like nothing was selected while Delete Selected Rule was on).
        palette = self._table.palette()
        for role in (QPalette.ColorRole.Highlight, QPalette.ColorRole.HighlightedText):
            palette.setColor(QPalette.ColorGroup.Inactive, role, palette.color(QPalette.ColorGroup.Active, role))
        self._table.setPalette(palette)
        header = self._table.horizontalHeader()
        # The # column numbers the rules, so it's easy to see how many there
        # are (and to tell them apart when the AI names a rule by number).
        header.setSectionResizeMode(_COLUMN_NUMBER, QHeaderView.ResizeMode.Fixed)
        self._table.setColumnWidth(_COLUMN_NUMBER, NUMBER_COLUMN_WIDTH)
        # Detected Text can be dragged wider or narrower; Will Be Read As
        # takes whatever width is left, so the list always fills the page.
        header.setSectionResizeMode(_COLUMN_FIND, QHeaderView.ResizeMode.Interactive)
        header.setSectionResizeMode(_COLUMN_REPLACE, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(_COLUMN_CASE, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(_COLUMN_KIND, QHeaderView.ResizeMode.ResizeToContents)
        self._table.setColumnWidth(_COLUMN_FIND, 280)
        header.setSectionResizeMode(_COLUMN_DELETE, QHeaderView.ResizeMode.ResizeToContents)
        # The Delete column is only there while picking rules to delete.
        self._table.setColumnHidden(_COLUMN_DELETE, True)
        header.setStyleSheet(TABLE_HEADER_STYLE)
        self._table.itemChanged.connect(self._on_item_changed)
        self._table.itemSelectionChanged.connect(self._update_buttons)
        self._table.cellDoubleClicked.connect(self._on_cell_double_clicked)
        self._table.installEventFilter(self)

        # Shown over the empty list. A table can't show placeholder text on
        # its own, so this sits in its viewport, sized to fill it.
        self._empty_label = QLabel(EMPTY_RULES_TEXT, self._table.viewport())
        self._empty_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._empty_label.setWordWrap(True)
        self._empty_label.setStyleSheet("color: #777777;")
        self._table.viewport().installEventFilter(self)
        return self._table

    # -- list -------------------------------------------------------------

    def showEvent(self, event) -> None:
        super().showEvent(event)
        QApplication.instance().installEventFilter(self)

    def hideEvent(self, event) -> None:
        super().hideEvent(event)
        QApplication.instance().removeEventFilter(self)

    def refresh(self) -> None:
        """Show the rules again after they were replaced from outside this
        page (a layout was loaded)."""
        self._enabled_box.blockSignals(True)
        self._enabled_box.setChecked(self.text_replacements.enabled)
        self._enabled_box.blockSignals(False)
        self._show_enabled()
        self._reload_table()

    def _on_enabled_toggled(self, checked: bool) -> None:
        self.text_replacements.enabled = checked
        self._show_enabled()
        self.layout_changed.emit()

    def _show_enabled(self) -> None:
        """While the switch is off, the rules and the buttons to change them are greyed out."""
        on = self.text_replacements.enabled
        for widget in (
            self._add_button,
            self._add_regex_button,
            self._add_changes_button,
            self._add_ai_button,
            self._table,
        ):
            widget.setEnabled(on)
        self._update_buttons()

    def _reload_table(self) -> None:
        # Rebuilt from scratch, so no rule stays selected by position alone;
        # callers that want one selected select it afterwards.
        self._table.clearSelection()
        self._table.blockSignals(True)
        self._table.setRowCount(len(self.text_replacements.rules))
        number_font = QFont(self._table.font())
        number_font.setPointSizeF(number_font.pointSizeF() - 1.5)
        for row, rule in enumerate(self.text_replacements.rules):
            number_item = QTableWidgetItem(str(row + 1))
            number_item.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable)
            number_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            number_item.setFont(number_font)
            number_item.setForeground(QColor("#777777"))
            self._table.setItem(row, _COLUMN_NUMBER, number_item)
            delete_item = QTableWidgetItem()
            delete_item.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsUserCheckable)
            delete_item.setCheckState(Qt.CheckState.Unchecked)
            self._table.setItem(row, _COLUMN_DELETE, delete_item)

            for column, text in ((_COLUMN_FIND, _find_cell_text(rule)), (_COLUMN_REPLACE, _replace_cell_text(rule))):
                item = QTableWidgetItem(text)
                if _opens_in_window(rule):
                    # Edited in the Regex Rule window instead (double-click
                    # or Enter), never directly in the cell.
                    item.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable)
                self._table.setItem(row, column, item)

            case_item = QTableWidgetItem()
            case_item.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsUserCheckable)
            case_item.setCheckState(Qt.CheckState.Checked if rule.match_case else Qt.CheckState.Unchecked)
            self._table.setItem(row, _COLUMN_CASE, case_item)

            kind_item = QTableWidgetItem("Changes" if rule.change else "Pattern" if rule.regex else "Text")
            kind_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            kind_item.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable)
            self._table.setItem(row, _COLUMN_KIND, kind_item)
            if self._delete_mode:
                for column in (_COLUMN_FIND, _COLUMN_REPLACE, _COLUMN_CASE, _COLUMN_KIND):
                    greyed = self._table.item(row, column)
                    greyed.setForeground(QColor("#9a9a9a"))
                    greyed.setFlags(Qt.ItemFlag.ItemIsSelectable)  # Not editable, and the Case box can't be changed.
            self._mark_row_validity(row)
        self._table.blockSignals(False)

        empty = not self.text_replacements.rules
        self._empty_label.setVisible(empty)
        # The placeholder text isn't focusable, so a screen reader hears it
        # as part of the (empty) list instead.
        self._table.setAccessibleDescription(
            EMPTY_RULES_TEXT
            if empty
            else "Double-click a cell, or press F2, to edit a text rule. Case Sensitive is a checkbox: press Space to toggle. "
            "On a pattern or changes rule, press Enter to open it."
        )
        self._update_buttons()

    def _mark_row_validity(self, row: int) -> None:
        error = rule_error(self.text_replacements.rules[row])
        for column in (_COLUMN_FIND, _COLUMN_REPLACE):
            item = self._table.item(row, column)
            item.setBackground(QBrush() if error is None else QColor(INVALID_RULE_BACKGROUND))
            item.setToolTip(error or "")

    def _selected_row(self) -> int | None:
        rows = self._table.selectionModel().selectedRows()
        return rows[0].row() if rows else None

    def _on_item_changed(self, item: QTableWidgetItem) -> None:
        row = item.row()
        rule = self.text_replacements.rules[row]
        column = item.column()
        if column == _COLUMN_FIND:
            rule.find = item.text()
        elif column == _COLUMN_REPLACE:
            rule.replace = item.text()
        elif column == _COLUMN_CASE:
            rule.match_case = item.checkState() == Qt.CheckState.Checked
        elif column == _COLUMN_DELETE:
            self._update_buttons()  # A delete box was checked.
            return
        else:
            return
        self.layout_changed.emit()
        self._table.blockSignals(True)
        self._mark_row_validity(row)
        self._table.blockSignals(False)
        self._update_buttons()

    def _update_buttons(self) -> None:
        row = self._selected_row()
        rule = self.text_replacements.rules[row] if row is not None else None
        if self._delete_mode:
            count = len(self._ticked_rows())
            self._delete_button.setText(f"Delete Selected ({count})")
            self._delete_button.setEnabled(count > 0)
        else:
            self._delete_button.setText(SELECT_LABEL)
            self._delete_button.setEnabled(bool(self.text_replacements.rules) and self.text_replacements.enabled)
        self._delete_all_button.setEnabled(bool(self.text_replacements.rules) and self.text_replacements.enabled)
        error = rule_error(rule) if rule is not None else None
        self._error_label.setText(f"This rule is skipped until it's fixed. {error}" if error else "")
        self._error_label.setVisible(bool(error))

    def _on_cell_double_clicked(self, row: int, _column: int) -> None:
        if _opens_in_window(self.text_replacements.rules[row]):
            self._edit_rule_in_window(row)

    def eventFilter(self, watched, event) -> bool:
        if event.type() == QEvent.Type.MouseButtonPress and isinstance(watched, QWidget):
            self._deselect_on_click_elsewhere(watched, event)
        if watched is self._table.viewport() and event.type() == QEvent.Type.Resize:
            self._empty_label.setGeometry(self._table.viewport().rect())
        # Enter (or F2) on a regex rule opens its window - the keyboard way
        # to do what double-clicking does.
        elif watched is self._table and event.type() == QEvent.Type.KeyPress:
            row = self._selected_row()
            if (
                row is not None
                and _opens_in_window(self.text_replacements.rules[row])
                and event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter, Qt.Key.Key_F2)
            ):
                self._edit_rule_in_window(row)
                return True
        return super().eventFilter(watched, event)

    def _deselect_on_click_elsewhere(self, clicked: QWidget, event) -> None:
        """A click anywhere outside the rules, or on the empty space below
        them, deselects the selected rule - except on Delete Selected Rule,
        which needs it."""
        if not self.isVisible() or self._selected_row() is None:
            return
        if clicked in (self._delete_button, self._cancel_delete_button, self._delete_all_button):
            return
        if clicked is self._table.viewport():
            if not self._table.indexAt(event.position().toPoint()).isValid():
                self._deselect()
            return
        if clicked is self._table or self._table.isAncestorOf(clicked):
            return  # A rule itself, the headers, or a cell being edited.
        self._deselect()

    def _deselect(self) -> None:
        # Also forgets the current cell, so no cell is left marked as the
        # one keys would act on.
        self._table.clearSelection()
        self._table.setCurrentIndex(QModelIndex())

    # -- actions ----------------------------------------------------------

    def _select_and_focus(self, row: int) -> None:
        self._table.selectRow(row)
        self._table.setFocus()

    def _on_add_rule(self) -> None:
        self.text_replacements.rules.append(ReplacementRule())
        self.layout_changed.emit()
        self._reload_table()
        # Selected, not opened for typing: its grey hint shows where to
        # double-click to fill it in.
        self._select_and_focus(len(self.text_replacements.rules) - 1)

    def _open_regex_dialog(self, index: int | None) -> ReplacementRule | None:
        rules = self.text_replacements.rules
        dialog = RegexRuleDialog(
            rules[index] if index is not None else None,
            other_rules_marking(rules, index),
            self.tts_service,
            self,
        )
        return dialog.rule() if dialog.exec() == QDialog.DialogCode.Accepted else None

    def _on_add_regex_rule(self) -> None:
        rule = self._open_regex_dialog(None)
        if rule is None:
            return
        self.text_replacements.rules.append(rule)
        self.layout_changed.emit()
        self._reload_table()
        self._select_and_focus(len(self.text_replacements.rules) - 1)

    def _open_changes_dialog(self, index: int | None) -> ReplacementRule | None:
        rules = self.text_replacements.rules
        dialog = ChangesRuleDialog(rules[index] if index is not None else None, self)
        return dialog.rule() if dialog.exec() == QDialog.DialogCode.Accepted else None

    def _on_add_changes_rule(self) -> None:
        rule = self._open_changes_dialog(None)
        if rule is None:
            return
        self.text_replacements.rules.append(rule)
        self.layout_changed.emit()
        self._reload_table()
        self._select_and_focus(len(self.text_replacements.rules) - 1)

    def _edit_rule_in_window(self, row: int) -> None:
        """Regex and Changes rules are edited in their own window, not in
        the list's cells."""
        if self.text_replacements.rules[row].change:
            rule = self._open_changes_dialog(row)
        else:
            rule = self._open_regex_dialog(row)
        if rule is None:
            return
        self.text_replacements.rules[row] = rule
        self.layout_changed.emit()
        self._reload_table()
        self._select_and_focus(row)

    def _on_add_with_ai(self) -> None:
        dialog = AiRulesDialog(self)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        added, skipped = add_new_rules(self.text_replacements.rules, dialog.rules())
        if added:
            self.layout_changed.emit()
        self._reload_table()
        lines = [f"{added} rule{'s' if added != 1 else ''} added." if added else "No rules were added."]
        if skipped:
            names = ", ".join(f'"{find}"' for find in skipped)
            lines.append(f"Skipped, because you already have a rule for that text: {names}.")
        QMessageBox.information(self, AI_BUTTON_NAME, "\n".join(lines))
        self._table.setFocus()

    def _ticked_rows(self) -> list[int]:
        return [
            row
            for row in range(self._table.rowCount())
            if self._table.item(row, _COLUMN_DELETE).checkState() == Qt.CheckState.Checked
        ]

    def _set_delete_mode(self, on: bool) -> None:
        self._delete_mode = on
        # Red only once it really deletes.
        self._delete_button.setStyleSheet(DANGER_BUTTON_STYLE if on else "")
        # The focus moves to the list first: a focused button that gets hidden or disabled would drop it on the sidebar.
        self._table.setFocus()
        self._cancel_delete_button.setVisible(on)
        self._delete_all_button.setVisible(on)
        # While picking, only the Delete boxes work: everything else is greyed out.
        for button in (self._add_button, self._add_regex_button, self._add_changes_button, self._add_ai_button):
            button.setEnabled(not on)
        self._table.setEditTriggers(
            QAbstractItemView.EditTrigger.NoEditTriggers
            if on
            else QAbstractItemView.EditTrigger.DoubleClicked | QAbstractItemView.EditTrigger.EditKeyPressed
        )
        self._table.setColumnHidden(_COLUMN_DELETE, not on)
        self._reload_table()

    def _on_delete_rule(self) -> None:
        if not self._delete_mode:
            self._set_delete_mode(True)
            return
        rows = self._ticked_rows()
        if not rows:
            return
        rules = self.text_replacements.rules
        names = "\n".join(f"  {_find_cell_text(rules[row]) or '(empty rule)'}" for row in rows[:12])
        names += f"\n  ... and {len(rows) - 12} more" if len(rows) > 12 else ""
        which = "this rule" if len(rows) == 1 else f"these {len(rows)} rules"
        answer = QMessageBox.question(
            self,
            "Delete Rules",
            f"Delete {which}?\n{names}\n\nThis can't be undone.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        for row in reversed(rows):
            del self.text_replacements.rules[row]
        self.layout_changed.emit()
        # Nothing is selected afterwards, on purpose: selecting the next
        # rule automatically made a second press delete a rule the user
        # never picked.
        self._set_delete_mode(False)

    def _on_delete_all(self) -> None:
        answer = QMessageBox.question(
            self,
            "Delete All",
            "Delete every text replacement rule?\nThis can't be undone.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        self.text_replacements.rules.clear()
        self.layout_changed.emit()
        self._reload_table()


def _opens_in_window(rule: ReplacementRule) -> bool:
    """Regex and Changes rules are edited in their own window, not typed
    into the list's cells."""
    return rule.regex or bool(rule.change)


def _find_cell_text(rule: ReplacementRule) -> str:
    if rule.change == CHANGE_NUMBER:
        return f"Number after: {rule.find}"
    if rule.change:
        return f"Text after: {rule.find}" if rule.find.strip() else "Any change in the text"
    return rule.find


def _replace_cell_text(rule: ReplacementRule) -> str:
    if rule.change == CHANGE_NUMBER:
        return f"{rule.higher_text} / {rule.lower_text}"
    if rule.change:
        return rule.changed_text
    return rule.replace

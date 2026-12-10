"""Program and gage UI behavior mixed into TaskListWindow.

TaskListWindow in task_window.py inherits this mixin. Program-tab setup, widget
signals, and user actions call these methods; they persist through ProgramStore
and invoke Excel export when requested.
"""

import copy
import uuid
from datetime import date

from PyQt6.QtCore import QSignalBlocker, QSize, QTimer, Qt, pyqtSignal
from PyQt6.QtGui import QColor
from PyQt6.QtWidgets import (
    QComboBox,
    QCompleter,
    QFrame,
    QGridLayout,
    QHeaderView,
    QHBoxLayout,
    QInputDialog,
    QLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QRadioButton,
    QTableView,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from excel_export import export_programs_to_open_excel
from task_storage import (
    HOMELINE_VALUES,
    PROGRAM_INFO_FIELDS,
    PROGRAM_MILESTONES,
    PROGRAM_TABLE_FIELDS,
    Program,
    ProgramGage,
)

PROGRAM_INFO_LAYOUT = {
    "Type": (0, 0),
    "Math": (0, 2),
    "Gage": (1, 0),
    "GD&T#": (1, 2),
    "Supplier": (2, 0),
    "Homeline": (2, 2),
    "TID#": (3, 0),
    "Gage#": (3, 2),
}

DRAFT_GAGE_ID = "__new_gage_draft__"
FROZEN_PROGRAM_COLUMNS = 2


class FreezeColumnHeaderView(QHeaderView):
    freezeRequested = pyqtSignal(int)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(Qt.Orientation.Horizontal, parent)
        self.setMinimumSectionSize(44)
        self.setSectionsClickable(True)
        self._frozen_column_count = 0
        self._freeze_buttons: dict[int, QToolButton] = {}
        self.sectionCountChanged.connect(self._refresh_freeze_buttons)
        self.sectionResized.connect(
            lambda _column, _old, _new: self._position_freeze_buttons()
        )
        self.sectionMoved.connect(
            lambda _column, _old, _new: self._position_freeze_buttons()
        )
        self.geometriesChanged.connect(self._position_freeze_buttons)
        self._refresh_freeze_buttons()

    def set_frozen_column_count(self, count: int) -> None:
        self._frozen_column_count = count
        self._update_freeze_buttons()

    def sectionSizeFromContents(self, logical_index: int) -> QSize:
        size = super().sectionSizeFromContents(logical_index)
        size.setWidth(size.width() + 22)
        return size

    def _refresh_freeze_buttons(self, *_args) -> None:
        for column in range(self.count()):
            if column not in self._freeze_buttons:
                button = QToolButton(self.viewport())
                button.setObjectName(f"freezeColumnButton_{column}")
                button.setText("F")
                button.setCheckable(True)
                button.setFixedSize(18, 18)
                button.setFocusPolicy(Qt.FocusPolicy.NoFocus)
                button.setToolTip(
                    "Freeze this column and all columns to its left. "
                    "Click a frozen column to unfreeze it and columns to its right."
                )
                button.setAccessibleName(f"Freeze through column {column + 1}")
                button.setStyleSheet(
                    "QToolButton { border: 1px solid #87909b; border-radius: 3px; "
                    "padding: 0; background: #f3f4f6; color: #4b5563; }"
                    "QToolButton:checked { background: #c6e7c4; "
                    "border-color: #3a7d44; color: #1d5e26; }"
                )
                button.clicked.connect(
                    lambda _checked=False, index=column: self.freezeRequested.emit(
                        index
                    )
                )
                self._freeze_buttons[column] = button
        for column in tuple(self._freeze_buttons):
            if column >= self.count():
                self._freeze_buttons.pop(column).deleteLater()
        self._update_freeze_buttons()

    def _update_freeze_buttons(self) -> None:
        for column, button in self._freeze_buttons.items():
            button.setChecked(column < self._frozen_column_count)
            button.setVisible(
                column < self.count() and not self.isSectionHidden(column)
            )
        self._position_freeze_buttons()

    def _position_freeze_buttons(self) -> None:
        for column, button in self._freeze_buttons.items():
            if column >= self.count() or self.isSectionHidden(column):
                button.hide()
                continue
            x = (
                self.sectionViewportPosition(column)
                + self.sectionSize(column)
                - button.width()
                - 2
            )
            y = (self.viewport().height() - button.height()) // 2
            button.move(x, y)
            button.show()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._position_freeze_buttons()

    def scrollContentsBy(self, dx: int, dy: int) -> None:
        super().scrollContentsBy(dx, dy)
        self._position_freeze_buttons()


class FrozenColumnTableWidget(QTableWidget):
    def __init__(
        self,
        rows: int,
        columns: int,
        frozen_columns: int,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(rows, columns, parent)
        self.frozen_columns = frozen_columns
        self.setHorizontalHeader(FreezeColumnHeaderView(self))
        self.frozen_view = QTableView(self)
        self.frozen_view.setHorizontalHeader(
            FreezeColumnHeaderView(self.frozen_view)
        )
        self.frozen_view.setModel(self.model())
        self.frozen_view.setSelectionModel(self.selectionModel())
        self.frozen_view.setEditTriggers(QTableView.EditTrigger.NoEditTriggers)
        self.frozen_view.setSelectionBehavior(
            QTableView.SelectionBehavior.SelectRows
        )
        self.frozen_view.setHorizontalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAlwaysOff
        )
        self.frozen_view.setVerticalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAlwaysOff
        )
        self.frozen_view.verticalHeader().hide()
        self.frozen_view.horizontalHeader().setSectionResizeMode(
            QHeaderView.ResizeMode.Fixed
        )
        self.frozen_view.setSortingEnabled(True)
        self.horizontalHeader().sectionResized.connect(
            self._sync_frozen_column_width
        )
        self.horizontalHeader().freezeRequested.connect(
            self._toggle_frozen_column
        )
        self.frozen_view.horizontalHeader().freezeRequested.connect(
            self._toggle_frozen_column
        )
        self.verticalScrollBar().valueChanged.connect(
            self.frozen_view.verticalScrollBar().setValue
        )
        self._frozen_column_widths = [
            self.columnWidth(column) for column in range(columns)
        ]
        self.set_frozen_column_count(frozen_columns)
        self._position_frozen_view()

    def _sync_frozen_column_width(
        self, column: int, _old_width: int, new_width: int
    ) -> None:
        if new_width > 0:
            self._frozen_column_widths[column] = new_width
            if column < self.frozen_columns:
                self.frozen_view.setColumnWidth(column, new_width)
            self._position_frozen_view()

    def _toggle_frozen_column(self, column: int) -> None:
        count = column if column < self.frozen_columns else column + 1
        self.set_frozen_column_count(count)

    def set_frozen_column_count(self, count: int) -> None:
        self.frozen_columns = max(0, min(count, self.columnCount()))
        for column in range(self.columnCount()):
            self.setColumnHidden(column, column < self.frozen_columns)
            self.frozen_view.setColumnHidden(
                column, column >= self.frozen_columns
            )
        for column in range(self.frozen_columns):
            self.frozen_view.setColumnWidth(
                column, self._frozen_column_widths[column]
            )
            self.frozen_view.resizeColumnToContents(column)
            self._frozen_column_widths[column] = self.frozen_view.columnWidth(
                column
            )
        self.horizontalHeader().set_frozen_column_count(self.frozen_columns)
        self.frozen_view.horizontalHeader().set_frozen_column_count(
            self.frozen_columns
        )
        self._position_frozen_view()

    def _position_frozen_view(self) -> None:
        frozen_width = sum(
            self.frozen_view.columnWidth(column)
            for column in range(self.frozen_columns)
        )
        self.frozen_view.setGeometry(
            self.verticalHeader().width(),
            0,
            frozen_width,
            self.viewport().height() + self.horizontalHeader().height(),
        )
        self.frozen_view.setVisible(self.frozen_columns > 0)
        if self.frozen_columns:
            self.frozen_view.raise_()

    def resize_frozen_columns_to_contents(self) -> None:
        for column in range(self.frozen_columns):
            self.frozen_view.resizeColumnToContents(column)
            self._frozen_column_widths[column] = self.frozen_view.columnWidth(
                column
            )
        self._position_frozen_view()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._position_frozen_view()


class ProgramManagementMixin:
    def _create_programs_page(self) -> QWidget:
        page = QWidget()
        page_layout = QVBoxLayout(page)
        page_layout.setContentsMargins(0, 8, 0, 0)
        page_layout.setSpacing(8)

        toolbar = QHBoxLayout()
        toolbar.addWidget(QLabel("Program information and milestone tracking"))
        toolbar.addStretch()
        add_program_button = QPushButton("Add Program")
        add_program_button.clicked.connect(
            lambda checked=False: self.add_program()
        )
        toolbar.addWidget(add_program_button)
        export_button = QPushButton("Write to Excel")
        export_button.setObjectName("secondary")
        export_button.clicked.connect(
            lambda checked=False: self.write_to_excel()
        )
        toolbar.addWidget(export_button)
        page_layout.addLayout(toolbar)

        self.program_tabs = QTabWidget()
        self.program_tabs.currentChanged.connect(
            lambda index: self._render_program_table()
        )
        page_layout.addWidget(self.program_tabs, 3)

        search_row = QHBoxLayout()
        search_row.addWidget(QLabel("Search all programs:"))
        self.program_search = QLineEdit()
        self.program_search.setPlaceholderText(
            "Program, type, supplier, gage, or gage number"
        )
        self.program_search.textChanged.connect(self._on_program_search_changed)
        search_row.addWidget(self.program_search, 1)
        page_layout.addLayout(search_row)

        preview_header = QHBoxLayout()
        preview_header.addWidget(QLabel("Data Preview"))
        preview_header.addStretch()
        self.delete_gage_button = QPushButton("Delete Selected Gage")
        self.delete_gage_button.setObjectName("secondary")
        self.delete_gage_button.setEnabled(False)
        self.delete_gage_button.clicked.connect(
            lambda checked=False: self.delete_selected_gage()
        )
        preview_header.addWidget(self.delete_gage_button)
        self.undo_gage_button = QPushButton("Undo Delete")
        self.undo_gage_button.setObjectName("secondary")
        self.undo_gage_button.setEnabled(False)
        self.undo_gage_button.setToolTip("Undo is available for 10 seconds.")
        self.undo_gage_button.clicked.connect(
            lambda checked=False: self.undo_delete_gage()
        )
        preview_header.addWidget(self.undo_gage_button)
        page_layout.addLayout(preview_header)
        self.program_table = FrozenColumnTableWidget(
            0,
            len(PROGRAM_TABLE_FIELDS) + len(PROGRAM_MILESTONES),
            FROZEN_PROGRAM_COLUMNS,
        )
        self.frozen_program_table = self.program_table.frozen_view
        headers = [label for label, _ in PROGRAM_TABLE_FIELDS]
        headers.extend(PROGRAM_MILESTONES)
        self.program_table.setHorizontalHeaderLabels(headers)
        self.program_table.setEditTriggers(
            QTableWidget.EditTrigger.DoubleClicked
            | QTableWidget.EditTrigger.EditKeyPressed
            | QTableWidget.EditTrigger.AnyKeyPressed
        )
        self.program_table.setSelectionBehavior(
            QTableWidget.SelectionBehavior.SelectRows
        )
        self.program_table.itemSelectionChanged.connect(
            lambda: self.delete_gage_button.setEnabled(
                self.program_table.currentRow() >= 0
            )
        )
        self.program_table.setHorizontalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAsNeeded
        )
        self.program_table.setVerticalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAsNeeded
        )
        self.program_table.setMinimumHeight(190)
        self.program_table.horizontalHeader().setSectionResizeMode(
            QHeaderView.ResizeMode.ResizeToContents
        )
        for column in range(self.program_table.columnCount()):
            color = (
                QColor("#a9d18e")
                if column < len(PROGRAM_TABLE_FIELDS)
                else QColor("#f4b183")
            )
            header_item = self.program_table.horizontalHeaderItem(column)
            header_item.setBackground(color)
            header_item.setForeground(QColor("#263238"))
        self.program_table.resize_frozen_columns_to_contents()
        page_layout.addWidget(self.program_table, 2)

        self._render_program_tabs()
        self._render_program_table()
        self.program_table.itemChanged.connect(self._update_milestone_from_table)
        self.program_table.setSortingEnabled(True)
        self.program_table.horizontalHeader().sortIndicatorChanged.connect(
            lambda column, order: QTimer.singleShot(
                0, self._apply_program_table_filter
            )
        )
        return page

    def _render_program_tabs(self) -> None:
        while self.program_tabs.count():
            page = self.program_tabs.widget(0)
            self.program_tabs.removeTab(0)
            page.deleteLater()
        self.program_controls.clear()

        if not self.programs:
            empty_state = QLabel(
                "Add a program to enter its details and track milestones."
            )
            empty_state.setAlignment(Qt.AlignmentFlag.AlignCenter)
            self.program_tabs.addTab(empty_state, "No programs")
            return

        for program in self.programs:
            page = self._create_program_page(program)
            self.program_tabs.addTab(page, program["name"] or "Untitled program")

    def _create_program_page(self, program: Program) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(10, 10, 10, 8)
        layout.setSpacing(10)

        name_row = QHBoxLayout()
        name_row.addWidget(QLabel("Program:"))
        name_input = QLineEdit(program["name"])
        name_input.setStyleSheet("background: #e2f0d9;")
        name_input.textEdited.connect(
            lambda value, program_id=program["id"]: self.update_program_value(
                program_id, "name", value
            )
        )
        name_row.addWidget(name_input, 1)
        layout.addLayout(name_row)

        gage_row = QHBoxLayout()
        gage_row.addWidget(QLabel("Select gage:"))
        selector = QComboBox()
        gage_row.addWidget(selector, 1)
        add_gage_button = QPushButton("Add Gage")
        add_gage_button.setEnabled(False)
        add_gage_button.clicked.connect(
            lambda checked=False, program_id=program["id"]: self.add_gage(program_id)
        )
        gage_row.addWidget(add_gage_button)
        new_gage_button = QPushButton("New Gage")
        new_gage_button.setObjectName("secondary")
        new_gage_button.clicked.connect(
            lambda checked=False, program_id=program["id"]: self.new_gage(program_id)
        )
        gage_row.addWidget(new_gage_button)
        layout.addLayout(gage_row)

        details_host = QWidget()
        details_layout = QHBoxLayout(details_host)
        details_layout.setContentsMargins(0, 0, 0, 0)
        layout.addWidget(details_host, 1)

        self.program_controls[program["id"]] = {
            "name": name_input,
            "selector": selector,
            "add_gage": add_gage_button,
            "new_gage": new_gage_button,
            "details_host": details_host,
        }
        self._refresh_gage_selector(program["id"])
        selector.currentIndexChanged.connect(
            lambda index, program_id=program["id"]: self._select_program_gage(
                program_id
            )
        )
        self._render_gage_details(program["id"])
        return page

    @staticmethod
    def _find_program_gage(program: Program, gage_id: str) -> ProgramGage | None:
        return next((gage for gage in program["gages"] if gage["id"] == gage_id), None)

    def _find_editing_gage(
        self, program: Program, gage_id: str
    ) -> ProgramGage | None:
        if gage_id == DRAFT_GAGE_ID:
            return self.program_drafts.get(program["id"])
        return self._find_program_gage(program, gage_id)

    @staticmethod
    def _gage_label(gage: ProgramGage, index: int) -> str:
        return gage["info"]["Gage"].strip() or f"Unnamed gage {index + 1}"

    def _refresh_gage_selector(self, program_id: str) -> None:
        program = next(item for item in self.programs if item["id"] == program_id)
        selector = self.program_controls[program_id]["selector"]
        active_id = selector.currentData()
        blocker = QSignalBlocker(selector)
        selector.clear()
        selected_index = -1
        for index, gage in enumerate(program["gages"]):
            selector.addItem(self._gage_label(gage, index), gage["id"])
            if gage["id"] == active_id:
                selected_index = index
        if program_id in self.program_drafts:
            selector.addItem("New gage (unsaved)", DRAFT_GAGE_ID)
            if active_id == DRAFT_GAGE_ID:
                selected_index = selector.count() - 1
        if selected_index < 0:
            selected_index = selector.findData(program["selected_gage_id"])
        if selected_index < 0 and program_id in self.program_drafts:
            selected_index = selector.findData(DRAFT_GAGE_ID)
        selector.setCurrentIndex(selected_index)
        del blocker

    def _render_gage_details(self, program_id: str) -> None:
        program = next(item for item in self.programs if item["id"] == program_id)
        controls = self.program_controls[program_id]
        details_host = controls["details_host"]
        details_layout = details_host.layout()
        self._clear_layout(details_layout)

        base_keys = {"name", "selector", "add_gage", "new_gage", "details_host"}
        for key in list(controls):
            if key not in base_keys:
                del controls[key]

        selector = controls["selector"]
        active_id = selector.currentData()
        gage = (
            self.program_drafts.get(program_id)
            if active_id == DRAFT_GAGE_ID
            else self._find_program_gage(program, active_id or "")
        )
        controls["add_gage"].setEnabled(
            gage is not None and active_id == DRAFT_GAGE_ID
        )
        if gage is None:
            empty_state = QLabel(
                "Choose New Gage to enter details, then Add Gage to save it."
            )
            empty_state.setAlignment(Qt.AlignmentFlag.AlignCenter)
            details_layout.addWidget(empty_state)
            return

        left_panel = QWidget()
        left_layout = QVBoxLayout(left_panel)
        left_layout.setContentsMargins(0, 0, 0, 0)

        info_grid = QGridLayout()
        info_grid.setObjectName(f"program-info-{program_id}-{gage['id']}")
        info_controls: dict[str, QWidget] = {}
        for field in PROGRAM_INFO_FIELDS:
            row, column = PROGRAM_INFO_LAYOUT[field]
            info_grid.addWidget(QLabel(f"{field}:"), row, column)
            if field == "Homeline":
                control = QComboBox()
                control.addItem("")
                control.addItems(HOMELINE_VALUES)
                control.setCurrentText(gage["info"][field])
                control.currentTextChanged.connect(
                    lambda value, program_id=program_id, gage_id=gage["id"], key=field:
                    self.update_gage_value(
                        program_id, gage_id, key, value
                    )
                )
            else:
                control = QLineEdit(gage["info"][field])
                if field in {"Type", "Supplier"}:
                    completer = QCompleter(
                        self._past_gage_values(field), control
                    )
                    completer.setCaseSensitivity(
                        Qt.CaseSensitivity.CaseInsensitive
                    )
                    completer.setFilterMode(Qt.MatchFlag.MatchStartsWith)
                    completer.setCompletionMode(
                        QCompleter.CompletionMode.PopupCompletion
                    )
                    control.setCompleter(completer)
                control.textChanged.connect(
                    lambda value, program_id=program_id, gage_id=gage["id"], key=field:
                    self.update_gage_value(
                        program_id, gage_id, key, value
                    )
                )
            control.setStyleSheet("background: #e2f0d9;")
            info_grid.addWidget(control, row, column + 1)
            info_controls[field] = control
        left_layout.addLayout(info_grid)

        milestones_box = QFrame()
        milestones_box.setStyleSheet(
            "QFrame { background: #fff2cc; border: 1px solid #f4b183; "
            "border-radius: 6px; }"
        )
        milestones_grid = QGridLayout(milestones_box)
        milestone_controls: dict[str, QWidget] = {}
        for index, milestone in enumerate(PROGRAM_MILESTONES):
            radio = QRadioButton(milestone)
            radio.setAutoExclusive(False)
            radio.setStyleSheet(
                "QRadioButton { background: transparent; border: none; }"
            )
            radio.setChecked(bool(gage["milestones"][milestone]))

            def mark_clicked(
                checked=False,
                program_id=program_id,
                gage_id=gage["id"],
                key=milestone,
            ):
                self.mark_program_milestone(program_id, gage_id, key)

            radio.clicked.connect(mark_clicked)
            milestones_grid.addWidget(radio, index // 4, index % 4)
            milestone_controls[milestone] = radio
        left_layout.addWidget(milestones_box)
        left_layout.addStretch()
        details_layout.addWidget(left_panel, 3)

        notes_panel = QWidget()
        notes_layout = QVBoxLayout(notes_panel)
        notes_layout.setContentsMargins(0, 0, 0, 0)
        notes_layout.addWidget(QLabel("Notes"))
        notes_input = QPlainTextEdit()
        notes_input.setPlaceholderText("Important information about this gage...")
        notes_input.setPlainText(gage["notes"])
        notes_input.textChanged.connect(
            lambda program_id=program_id, gage_id=gage["id"], editor=notes_input:
            self.update_gage_notes(program_id, gage_id, editor.toPlainText())
        )
        notes_layout.addWidget(notes_input, 1)
        details_layout.addWidget(notes_panel, 2)

        controls.update({
            **info_controls,
            "notes": notes_input,
            **{
                f"milestone:{milestone}": control
                for milestone, control in milestone_controls.items()
            },
        })

    def _past_gage_values(self, field: str) -> list[str]:
        values = {}
        for program in self.programs:
            for gage in program["gages"]:
                value = gage["info"][field].strip()
                if value:
                    values.setdefault(value.casefold(), value)
        return sorted(values.values(), key=str.casefold)

    @staticmethod
    def _clear_layout(layout: QLayout) -> None:
        while layout.count():
            item = layout.takeAt(0)
            widget = item.widget()
            child_layout = item.layout()
            if widget is not None:
                widget.deleteLater()
            elif child_layout is not None:
                TaskListWindow._clear_layout(child_layout)
                child_layout.deleteLater()

    def _select_program_gage(self, program_id: str) -> None:
        program = next(item for item in self.programs if item["id"] == program_id)
        selector = self.program_controls[program_id]["selector"]
        gage_id = selector.currentData()
        if gage_id == DRAFT_GAGE_ID:
            self._render_gage_details(program_id)
            return
        if not gage_id or gage_id == program["selected_gage_id"]:
            return
        previous = program["selected_gage_id"]
        program["selected_gage_id"] = gage_id
        if not self.save_programs():
            program["selected_gage_id"] = previous
            self._refresh_gage_selector(program_id)
            return
        self._render_gage_details(program_id)
        self._render_program_table()

    def add_gage(self, program_id: str) -> None:
        program = next(item for item in self.programs if item["id"] == program_id)
        draft = self.program_drafts.get(program_id)
        if draft is None:
            return
        name = draft["info"]["Gage"].strip()
        if not name:
            QMessageBox.warning(
                self, "Gage name required", "Enter a gage name or number."
            )
            return
        if any(
            gage["info"]["Gage"].strip().casefold() == name.casefold()
            for gage in program["gages"]
        ):
            QMessageBox.warning(
                self, "Gage already exists", "Choose a unique gage name or number."
            )
            return

        saved_gage = copy.deepcopy(draft)
        saved_gage["id"] = uuid.uuid4().hex
        saved_gage["info"]["Gage"] = name
        previous_selection = program["selected_gage_id"]
        program["gages"].append(saved_gage)
        program["selected_gage_id"] = saved_gage["id"]
        if not self.save_programs():
            program["gages"].pop()
            program["selected_gage_id"] = previous_selection
            return
        del self.program_drafts[program_id]
        self._refresh_gage_selector(program_id)
        self._render_gage_details(program_id)
        self._render_program_table()

    def new_gage(self, program_id: str) -> None:
        draft = self.program_drafts.get(program_id)
        if draft is not None and (
            any(draft["info"].values())
            or any(draft["milestones"].values())
            or draft["notes"]
        ):
            answer = QMessageBox.question(
                self,
                "Discard unsaved gage?",
                "Discard this unsaved gage and start a blank one?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if answer != QMessageBox.StandardButton.Yes:
                return

        self.program_drafts[program_id] = {
            "id": DRAFT_GAGE_ID,
            "info": {field: "" for field in PROGRAM_INFO_FIELDS},
            "milestones": {milestone: "" for milestone in PROGRAM_MILESTONES},
            "notes": "",
        }
        self._set_save_status("Saved", "#16803c")
        self._refresh_gage_selector(program_id)
        selector = self.program_controls[program_id]["selector"]
        selector.setCurrentIndex(selector.findData(DRAFT_GAGE_ID))
        self._render_gage_details(program_id)

    def add_program(self, name: str | None = None) -> None:
        if name is None:
            name, accepted = QInputDialog.getText(self, "Add program", "Program name:")
            if not accepted:
                return
        name = name.strip()
        if not name:
            QMessageBox.warning(self, "Program name required", "Enter a program name.")
            return
        if any(
            program["name"].casefold() == name.casefold()
            for program in self.programs
        ):
            QMessageBox.warning(
                self, "Program already exists", "Choose a unique program name."
            )
            return

        program: Program = {
            "id": uuid.uuid4().hex,
            "name": name,
            "gages": [],
            "selected_gage_id": "",
        }
        self.programs.append(program)
        if not self.save_programs():
            self.programs.pop()
            return
        self._render_program_tabs()
        self._render_program_table()
        self.program_tabs.setCurrentIndex(self.program_tabs.count() - 1)
        self.new_gage(program["id"])

    def save_programs(self) -> bool:
        try:
            self.program_store.save(self.programs)
        except OSError as error:
            self._set_save_status("Program save failed", "#b42318")
            QMessageBox.critical(
                self,
                "Could not save programs",
                f"Program changes could not be saved:\n{error}",
            )
            return False
        self._set_save_status("Saved", "#16803c")
        return True

    def write_to_excel(self) -> None:
        try:
            result = export_programs_to_open_excel(self.programs)
        except RuntimeError as error:
            QMessageBox.warning(self, "Could not write to Excel", str(error))
            return
        QMessageBox.information(
            self,
            "Excel updated",
            f"Verified {result.rows_written} gage row(s) in the Gage Summary "
            f"worksheet of '{result.workbook_name}'. The worksheet is now "
            "selected in Excel. Save the workbook to keep these changes.",
        )

    def delete_selected_gage(self) -> None:
        row = self.program_table.currentRow()
        if row < 0:
            return

        first_cell = self.program_table.item(row, 0)
        gage_id = first_cell.data(Qt.ItemDataRole.UserRole) if first_cell else None
        program_id = (
            first_cell.data(Qt.ItemDataRole.UserRole + 1) if first_cell else None
        )
        program = next(
            (entry for entry in self.programs if entry["id"] == program_id), None
        )
        if program is None:
            return
        gage = self._find_program_gage(program, gage_id or "")
        if gage is None:
            return
        gage_index = program["gages"].index(gage)
        name = gage["info"]["Gage"].strip() or "this unnamed gage"
        answer = QMessageBox.question(
            self,
            "Delete gage",
            f"Delete {name} and its saved details?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return

        previous = copy.deepcopy(program)
        previous_selection = program["selected_gage_id"]
        program["gages"].pop(gage_index)
        if program["selected_gage_id"] == gage["id"]:
            program["selected_gage_id"] = (
                program["gages"][min(gage_index, len(program["gages"]) - 1)]["id"]
                if program["gages"]
                else ""
            )
        if not self.save_programs():
            program.update(previous)
            return

        self._gage_undo_generation += 1
        generation = self._gage_undo_generation
        self._gage_undo = (
            program["id"],
            copy.deepcopy(gage),
            gage_index,
            previous_selection,
            program["selected_gage_id"],
        )
        self.undo_gage_button.setEnabled(True)
        QTimer.singleShot(
            10_000, lambda generation=generation: self._expire_gage_undo(generation)
        )
        self._refresh_gage_selector(program["id"])
        self._render_gage_details(program["id"])
        self._render_program_table()

    def _expire_gage_undo(self, generation: int) -> None:
        if generation != self._gage_undo_generation:
            return
        self._gage_undo = None
        self.undo_gage_button.setEnabled(False)

    def undo_delete_gage(self) -> None:
        if self._gage_undo is None:
            return
        program_id, gage, original_index, selected_before, selected_after = (
            self._gage_undo
        )
        program = next(
            (entry for entry in self.programs if entry["id"] == program_id), None
        )
        if program is None:
            self._expire_gage_undo(self._gage_undo_generation)
            return

        deleted_name = gage["info"]["Gage"].strip().casefold()
        if deleted_name and any(
            item["info"]["Gage"].strip().casefold() == deleted_name
            for item in program["gages"]
        ):
            QMessageBox.warning(
                self,
                "Could not undo deletion",
                "A gage with this name or number already exists.",
            )
            return

        previous = copy.deepcopy(program)
        insert_at = min(original_index, len(program["gages"]))
        program["gages"].insert(insert_at, copy.deepcopy(gage))
        if program["selected_gage_id"] == selected_after:
            program["selected_gage_id"] = selected_before
        if not self.save_programs():
            program.update(previous)
            return

        self._gage_undo_generation += 1
        self._gage_undo = None
        self.undo_gage_button.setEnabled(False)
        self._refresh_gage_selector(program_id)
        self._render_gage_details(program_id)
        self._render_program_table()

    def update_program_value(self, program_id: str, field: str, value: str) -> None:
        program = next(
            (item for item in self.programs if item["id"] == program_id), None
        )
        if program is None:
            return
        previous = copy.deepcopy(program)
        if field == "name":
            name = value.strip()
            if any(
                item["id"] != program_id
                and item["name"].casefold() == name.casefold()
                for item in self.programs
            ):
                control = self.program_controls[program_id]["name"]
                blocker = QSignalBlocker(control)
                control.setText(previous["name"])
                del blocker
                QMessageBox.warning(
                    self, "Program already exists", "Choose a unique program name."
                )
                return
            program["name"] = name
        if not self.save_programs():
            program.update(previous)
            control = self.program_controls[program_id][field]
            blocker = QSignalBlocker(control)
            control.setText(previous["name"])
            del blocker
            return
        if field == "name":
            tab_index = next(
                index
                for index, item in enumerate(self.programs)
                if item["id"] == program_id
            )
            self.program_tabs.setTabText(
                tab_index, program["name"] or "Untitled program"
            )
            self._update_program_name_preview(program)

    def update_gage_value(
        self, program_id: str, gage_id: str, field: str, value: str
    ) -> None:
        program = next(
            (item for item in self.programs if item["id"] == program_id), None
        )
        if program is None:
            return
        gage = self._find_editing_gage(program, gage_id)
        if gage is None:
            return
        previous = copy.deepcopy(gage)
        if field == "Gage" and value.strip() and any(
            item["id"] != gage_id
            and item["info"]["Gage"].strip().casefold() == value.strip().casefold()
            for item in program["gages"]
        ):
            control = self.program_controls[program_id]["Gage"]
            blocker = QSignalBlocker(control)
            control.setText(previous["info"]["Gage"])
            del blocker
            QMessageBox.warning(
                self, "Gage already exists", "Choose a unique gage name or number."
            )
            return
        gage["info"][field] = value
        if gage_id == DRAFT_GAGE_ID:
            self._set_save_status("Unsaved gage entry", "#9a6700")
            return
        if not self.save_programs():
            gage.update(previous)
            control = self.program_controls[program_id][field]
            blocker = QSignalBlocker(control)
            if isinstance(control, QComboBox):
                control.setCurrentText(previous["info"][field])
            elif isinstance(control, QLineEdit):
                control.setText(previous["info"][field])
            del blocker
            return
        if field == "Gage":
            self._refresh_gage_selector(program_id)
        self._update_gage_info_preview(program, gage, field)

    def _update_program_name_preview(self, program: Program) -> None:
        signals_were_blocked = self.program_table.blockSignals(True)
        try:
            items = [
                self.program_table.item(row, 0)
                for row in range(self.program_table.rowCount())
                if self.program_table.item(row, 0) is not None
                and self.program_table.item(row, 0).data(
                    Qt.ItemDataRole.UserRole + 1
                )
                == program["id"]
            ]
            for item in items:
                item.setText(program["name"])
        finally:
            self.program_table.blockSignals(signals_were_blocked)
        if self._program_table_all_programs:
            self._apply_program_table_filter()

    def _update_gage_info_preview(
        self, program: Program, gage: ProgramGage, field: str
    ) -> None:
        column = next(
            (
                index
                for index, (_, info_field) in enumerate(PROGRAM_TABLE_FIELDS)
                if info_field == field
            ),
            None,
        )
        if column is None:
            return
        row = next(
            (
                index
                for index in range(self.program_table.rowCount())
                if self.program_table.item(index, 0) is not None
                and self.program_table.item(index, 0).data(
                    Qt.ItemDataRole.UserRole
                ) == gage["id"]
                and self.program_table.item(index, 0).data(
                    Qt.ItemDataRole.UserRole + 1
                ) == program["id"]
            ),
            None,
        )
        if row is None:
            return
        item = self.program_table.item(row, column)
        if item is None:
            return
        signals_were_blocked = self.program_table.blockSignals(True)
        try:
            item.setText(gage["info"][field])
        finally:
            self.program_table.blockSignals(signals_were_blocked)
        if self._program_table_all_programs:
            self._apply_program_table_filter()

    def mark_program_milestone(
        self, program_id: str, gage_id: str, milestone: str
    ) -> None:
        program = next(
            (item for item in self.programs if item["id"] == program_id), None
        )
        if program is None:
            return
        gage = self._find_editing_gage(program, gage_id)
        if gage is None:
            return
        previous = gage["milestones"][milestone]
        gage["milestones"][milestone] = date.today().isoformat()
        if gage_id == DRAFT_GAGE_ID:
            self._set_save_status("Unsaved gage entry", "#9a6700")
            return
        if not self.save_programs():
            gage["milestones"][milestone] = previous
            if program["selected_gage_id"] == gage_id:
                control = self.program_controls[program_id][f"milestone:{milestone}"]
                blocker = QSignalBlocker(control)
                control.setChecked(bool(previous))
                del blocker
            return
        if program["selected_gage_id"] == gage_id:
            control = self.program_controls[program_id][f"milestone:{milestone}"]
            blocker = QSignalBlocker(control)
            control.setChecked(True)
            del blocker
        self._render_program_table()

    def update_gage_notes(self, program_id: str, gage_id: str, notes: str) -> None:
        program = next(
            (item for item in self.programs if item["id"] == program_id), None
        )
        if program is None:
            return
        gage = self._find_editing_gage(program, gage_id)
        if gage is None:
            return
        previous = gage["notes"]
        gage["notes"] = notes
        if gage_id == DRAFT_GAGE_ID:
            self._set_save_status("Unsaved gage entry", "#9a6700")
            return
        if not self.save_programs():
            gage["notes"] = previous
            control = self.program_controls[program_id]["notes"]
            blocker = QSignalBlocker(control)
            control.setPlainText(previous)
            del blocker

    def _render_program_table(self) -> None:
        signals_were_blocked = self.program_table.blockSignals(True)
        sorting_was_enabled = self.program_table.isSortingEnabled()
        try:
            self.program_table.setSortingEnabled(False)
            self.program_table.clearSelection()
            self.program_table.setCurrentCell(-1, -1)
            program_index = self.program_tabs.currentIndex()
            query = self.program_search.text().strip()
            self._program_table_all_programs = bool(query)
            program_rows = []
            if query:
                program_rows = [
                    (program, gage)
                    for program in self.programs
                    for gage in program["gages"]
                ]
            elif 0 <= program_index < len(self.programs):
                program = self.programs[program_index]
                program_rows = [(program, gage) for gage in program["gages"]]
            self.program_table.setRowCount(len(program_rows))
            for row, (program, gage) in enumerate(program_rows):
                values = [program["name"]]
                values.extend(
                    gage["info"][field]
                    for _, field in PROGRAM_TABLE_FIELDS[1:]
                )
                values.extend(
                    gage["milestones"][milestone]
                    for milestone in PROGRAM_MILESTONES
                )
                for column, value in enumerate(values):
                    item = QTableWidgetItem(value)
                    item.setData(Qt.ItemDataRole.UserRole, gage["id"])
                    item.setData(Qt.ItemDataRole.UserRole + 1, program["id"])
                    if column >= len(PROGRAM_TABLE_FIELDS):
                        item.setFlags(item.flags() | Qt.ItemFlag.ItemIsEditable)
                    else:
                        item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
                    self.program_table.setItem(row, column, item)
            self.program_table.resize_frozen_columns_to_contents()
        finally:
            self.program_table.setSortingEnabled(sorting_was_enabled)
            self.program_table.blockSignals(signals_were_blocked)
            self._apply_program_table_filter()
            self.delete_gage_button.setEnabled(
                self.program_table.currentRow() >= 0
            )

    def _on_program_search_changed(self, value: str) -> None:
        search_all_programs = bool(value.strip())
        if search_all_programs != self._program_table_all_programs:
            self._render_program_table()
            return
        self.program_table.clearSelection()
        self.program_table.setCurrentCell(-1, -1)
        self._apply_program_table_filter()
        self.delete_gage_button.setEnabled(False)

    def _apply_program_table_filter(self) -> None:
        query = self.program_search.text().strip().casefold()
        active_index = self.program_tabs.currentIndex()
        active_program_id = (
            self.programs[active_index]["id"]
            if 0 <= active_index < len(self.programs)
            else ""
        )
        programs_by_id = {program["id"]: program for program in self.programs}
        gages_by_key = {
            (program["id"], gage["id"]): gage
            for program in self.programs
            for gage in program["gages"]
        }
        for row in range(self.program_table.rowCount()):
            item = self.program_table.item(row, 0)
            if item is None:
                self.program_table.setRowHidden(row, True)
                self.frozen_program_table.setRowHidden(row, True)
                continue
            program_id = item.data(Qt.ItemDataRole.UserRole + 1)
            gage_id = item.data(Qt.ItemDataRole.UserRole)
            program = programs_by_id.get(program_id)
            gage = gages_by_key.get((program_id, gage_id))
            if program is None or gage is None:
                self.program_table.setRowHidden(row, True)
                self.frozen_program_table.setRowHidden(row, True)
                continue
            searchable_values = (
                program["name"],
                gage["info"]["Type"],
                gage["info"]["Supplier"],
                gage["info"]["Gage"],
                gage["info"]["Gage#"],
            )
            in_scope = self._program_table_all_programs or (
                program_id == active_program_id
            )
            matches = not query or any(
                query in value.casefold() for value in searchable_values
            )
            self.program_table.setRowHidden(row, not (in_scope and matches))
            self.frozen_program_table.setRowHidden(
                row, not (in_scope and matches)
            )

    def _update_milestone_from_table(self, item: QTableWidgetItem) -> None:
        milestone_column = item.column() - len(PROGRAM_TABLE_FIELDS)
        if (
            milestone_column < 0
            or milestone_column >= len(PROGRAM_MILESTONES)
        ):
            return

        program_id = item.data(Qt.ItemDataRole.UserRole + 1)
        program = next(
            (entry for entry in self.programs if entry["id"] == program_id), None
        )
        if program is None:
            return
        gage_id = item.data(Qt.ItemDataRole.UserRole)
        gage = self._find_program_gage(program, gage_id or "")
        if gage is None:
            return
        milestone = PROGRAM_MILESTONES[milestone_column]
        previous = gage["milestones"][milestone]
        value = item.text().strip()
        if value:
            try:
                if date.fromisoformat(value).isoformat() != value:
                    raise ValueError
            except ValueError:
                QMessageBox.warning(
                    self,
                    "Invalid milestone date",
                    "Enter a date as YYYY-MM-DD, or clear the cell.",
                )
                blocker = QSignalBlocker(self.program_table)
                item.setText(previous)
                del blocker
                return

        gage["milestones"][milestone] = value
        if not self.save_programs():
            gage["milestones"][milestone] = previous
            blocker = QSignalBlocker(self.program_table)
            item.setText(previous)
            del blocker
        else:
            blocker = QSignalBlocker(self.program_table)
            item.setText(value)
            del blocker

        active_program_index = self.program_tabs.currentIndex()
        if (
            0 <= active_program_index < len(self.programs)
            and self.programs[active_program_index]["id"] == program["id"]
            and program["selected_gage_id"] == gage["id"]
        ):
            control = self.program_controls[program["id"]][f"milestone:{milestone}"]
            blocker = QSignalBlocker(control)
            control.setChecked(bool(gage["milestones"][milestone]))
            del blocker

"""Main application window and page construction.

task_list.py constructs TaskListWindow at application startup. This module
owns the top-level layout and task-page controls. It composes
ProgramManagementMixin and TaskWorkflowMixin, which handle program/gage and
task behaviors respectively.
"""

from PyQt6.QtCore import Qt
from PyQt6.QtWidgets import (
    QComboBox,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QPlainTextEdit,
    QPushButton,
    QScrollArea,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from task_storage import (
    ProgramGage,
    ProgramStore,
    TaskStore,
)

from program_management import ProgramManagementMixin
from task_workflows import TaskWorkflowMixin


class TaskListWindow(QMainWindow, ProgramManagementMixin, TaskWorkflowMixin):
    def __init__(
        self,
        store: TaskStore,
        popup: bool = False,
        program_store: ProgramStore | None = None,
    ) -> None:
        super().__init__()
        self.store = store
        self.tasks = store.load()
        self.program_store = program_store or ProgramStore(
            store.path.with_name("programs.json")
        )
        self.programs = self.program_store.load()
        self.program_controls: dict[str, dict[str, QWidget]] = {}
        self.program_drafts: dict[str, ProgramGage] = {}
        self.task_search_inputs: dict[str, QLineEdit] = {}
        self.task_sort_inputs: dict[str, QComboBox] = {}
        self._program_table_all_programs = False
        self._gage_undo: tuple[str, ProgramGage, int, str, str] | None = None
        self._gage_undo_generation = 0
        self.popup = popup
        self.setWindowTitle("Task List")
        self.setMinimumSize(760, 600)
        self.resize(980, 780)
        if popup:
            self.setWindowFlag(Qt.WindowType.WindowStaysOnTopHint, True)

        self.setStyleSheet(
            """
            QMainWindow { background: #f5f7fb; }
            QLabel#title { color: #17233c; font-size: 25px; font-weight: 700; }
            QLabel#subtitle { color: #667085; font-size: 13px; }
            QPlainTextEdit {
                background: white; border: 1px solid #d8deea; border-radius: 9px;
                padding: 10px; font-size: 14px;
            }
            QPushButton {
                background: #315ee7; color: white; border: none; border-radius: 8px;
                padding: 9px 14px; font-weight: 600;
            }
            QPushButton:hover { background: #254dcc; }
            QPushButton#secondary {
                background: white; color: #344054; border: 1px solid #d8deea;
            }
            QPushButton#secondary:hover { background: #eef1f7; }
            QFrame#taskRow {
                background: white; border: 1px solid #e3e7ef; border-radius: 8px;
            }
            QCheckBox { color: #25314a; spacing: 10px; font-size: 14px; }
            QCheckBox::indicator { width: 18px; height: 18px; }
            QCheckBox:checked { color: #8791a3; }
            """
        )

        central = QWidget()
        self.setCentralWidget(central)
        layout = QVBoxLayout(central)
        layout.setContentsMargins(24, 22, 24, 20)
        layout.setSpacing(12)

        title = QLabel("Your task list")
        title.setObjectName("title")
        layout.addWidget(title)

        self.tabs = QTabWidget()
        self.task_views: dict[str, tuple[QLabel, QVBoxLayout]] = {}
        self.tabs.addTab(self._create_task_page("current"), "Current")
        self.tabs.addTab(self._create_task_page("history"), "History")
        self.tabs.addTab(self._create_programs_page(), "Programs")
        layout.addWidget(self.tabs, 1)

        self.save_status_label = QLabel("All changes saved")
        self.save_status_label.setAlignment(Qt.AlignmentFlag.AlignRight)
        self.save_status_label.setStyleSheet("color: #667085; font-size: 12px;")
        layout.addWidget(self.save_status_label)

        self.task_controls = QWidget()
        controls_layout = QVBoxLayout(self.task_controls)
        controls_layout.setContentsMargins(0, 0, 0, 0)
        self.input = QPlainTextEdit()
        self.input.setPlaceholderText(
            "Add tasks here, one per line\nExample:\n- Review notes\n- Send the update"
        )
        self.input.setMaximumHeight(100)
        self.input.setTabChangesFocus(True)
        controls_layout.addWidget(self.input)

        buttons = QHBoxLayout()
        add_button = QPushButton("Add tasks")
        add_button.clicked.connect(self.add_tasks)
        buttons.addWidget(add_button)
        clear_button = QPushButton("Remove completed")
        clear_button.setObjectName("secondary")
        clear_button.clicked.connect(self.remove_completed)
        buttons.addWidget(clear_button)
        controls_layout.addLayout(buttons)
        layout.addWidget(self.task_controls)
        self.tabs.currentChanged.connect(
            lambda index: self.task_controls.setVisible(index != 2)
        )
        self.render_tasks()

    def _create_task_page(self, view: str) -> QWidget:
        page = QWidget()
        page_layout = QVBoxLayout(page)
        page_layout.setContentsMargins(0, 8, 0, 0)

        search_row = QHBoxLayout()
        search_input = QLineEdit()
        search_input.setPlaceholderText(f"Search {view} tasks...")
        search_input.textChanged.connect(
            lambda value, view=view: self.render_tasks()
        )
        self.task_search_inputs[view] = search_input
        search_row.addWidget(search_input, 1)

        sort_selector = QComboBox()
        sort_selector.setAccessibleName(f"Sort {view} tasks")
        sort_selector.addItem("Default order", "default")
        sort_selector.addItem("Priority: High to Low", "priority_desc")
        sort_selector.addItem("Priority: Low to High", "priority_asc")
        sort_selector.addItem("Oldest first", "created_asc")
        sort_selector.addItem("Newest first", "created_desc")
        sort_selector.currentIndexChanged.connect(
            lambda index: self.render_tasks()
        )
        self.task_sort_inputs[view] = sort_selector
        search_row.addWidget(QLabel("Sort:"))
        search_row.addWidget(sort_selector)
        page_layout.addLayout(search_row)

        summary = QLabel()
        summary.setObjectName("subtitle")
        page_layout.addWidget(summary)

        task_container = QWidget()
        task_layout = QVBoxLayout(task_container)
        task_layout.setContentsMargins(0, 0, 0, 0)
        task_layout.setSpacing(8)
        task_layout.addStretch()

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll.setWidget(task_container)
        page_layout.addWidget(scroll, 1)

        self.task_views[view] = (summary, task_layout)
        return page

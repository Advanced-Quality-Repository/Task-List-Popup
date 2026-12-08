"""Task editing and completion-note dialogs.

TaskWorkflowMixin in task_workflows.py opens TaskEditorDialog when a task is
edited and CompletionNoteDialog before a task is completed.
"""

from PyQt6.QtCore import QDate
from PyQt6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDateEdit,
    QDialog,
    QDialogButtonBox,
    QHBoxLayout,
    QLabel,
    QPlainTextEdit,
    QVBoxLayout,
    QWidget,
)

from task_storage import TASK_PRIORITIES


class TaskEditorDialog(QDialog):
    def __init__(
        self,
        task: str,
        notes: str,
        due_date: str = "",
        priority: str = "Normal",
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Edit task")
        self.setMinimumWidth(400)

        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("Task"))
        self.task_input = QPlainTextEdit()
        self.task_input.setPlainText(task)
        self.task_input.setMaximumHeight(90)
        layout.addWidget(self.task_input)

        layout.addWidget(QLabel("Notes (shown below the task)"))
        self.notes_input = QPlainTextEdit()
        self.notes_input.setPlaceholderText("Add notes or details...")
        self.notes_input.setPlainText(notes)
        self.notes_input.setMinimumHeight(110)
        layout.addWidget(self.notes_input)

        due_date_row = QHBoxLayout()
        self.due_date_enabled = QCheckBox("Due date")
        due_date_row.addWidget(self.due_date_enabled)
        self.due_date_input = QDateEdit()
        self.due_date_input.setCalendarPopup(True)
        self.due_date_input.setDisplayFormat("yyyy-MM-dd")
        parsed_due_date = QDate.fromString(due_date, "yyyy-MM-dd")
        self.due_date_input.setDate(
            parsed_due_date if parsed_due_date.isValid() else QDate.currentDate()
        )
        self.due_date_enabled.setChecked(bool(due_date))
        self.due_date_input.setEnabled(bool(due_date))
        self.due_date_enabled.toggled.connect(self.due_date_input.setEnabled)
        due_date_row.addWidget(self.due_date_input)
        due_date_row.addStretch()
        layout.addLayout(due_date_row)

        priority_row = QHBoxLayout()
        priority_row.addWidget(QLabel("Priority"))
        self.priority_input = QComboBox()
        self.priority_input.addItems(TASK_PRIORITIES)
        self.priority_input.setCurrentText(
            priority if priority in TASK_PRIORITIES else "Normal"
        )
        priority_row.addWidget(self.priority_input)
        priority_row.addStretch()
        layout.addLayout(priority_row)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Save
            | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def values(self) -> tuple[str, str, str, str]:
        return (
            self.task_input.toPlainText().strip(),
            self.notes_input.toPlainText().strip(),
            self.due_date_input.date().toString("yyyy-MM-dd")
            if self.due_date_enabled.isChecked()
            else "",
            self.priority_input.currentText(),
        )

class CompletionNoteDialog(QDialog):
    def __init__(self, task: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Complete task")
        self.setMinimumWidth(400)

        layout = QVBoxLayout(self)
        layout.addWidget(QLabel(f"What did you do to close this task?\n{task}"))
        self.note_input = QPlainTextEdit()
        self.note_input.setPlaceholderText("Add a closing note (optional)...")
        self.note_input.setMinimumHeight(100)
        layout.addWidget(self.note_input)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Save
            | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.button(QDialogButtonBox.StandardButton.Save).setText("Complete")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def note(self) -> str:
        return self.note_input.toPlainText().strip()

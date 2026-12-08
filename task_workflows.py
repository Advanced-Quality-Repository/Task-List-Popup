"""Task-list rendering, sorting, persistence, and user actions.

TaskListWindow in task_window.py inherits this mixin. Window signals and
task-card buttons call these methods to add, edit, complete, sort, and remove
tasks; updates are persisted through TaskStore.
"""

import html
import uuid
from datetime import date

from PyQt6.QtCore import QSignalBlocker, Qt
from PyQt6.QtGui import QFont
from PyQt6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QSizePolicy,
    QVBoxLayout,
)

from task_dialogs import CompletionNoteDialog, TaskEditorDialog
from task_storage import TASK_PRIORITIES, Task
from task_utils import parse_tasks


class TaskWorkflowMixin:
    def save_tasks(self) -> bool:
        try:
            self.store.save(self.tasks)
        except OSError as error:
            self._set_save_status("Task save failed", "#b42318")
            QMessageBox.critical(
                self,
                "Could not save tasks",
                f"Your changes could not be saved:\n{error}",
            )
            return False
        self._set_save_status("Saved", "#16803c")
        return True

    def _set_save_status(self, text: str, color: str) -> None:
        self.save_status_label.setText(text)
        self.save_status_label.setStyleSheet(
            f"color: {color}; font-size: 12px;"
        )

    def render_tasks(self) -> None:
        for view, (summary, task_layout) in self.task_views.items():
            while task_layout.count() > 1:
                item = task_layout.takeAt(0)
                widget = item.widget()
                if widget is not None:
                    widget.deleteLater()

            status_tasks = [
                task
                for task in self.tasks
                if task["completed"] == (view == "history")
            ]
            query = self.task_search_inputs[view].text().strip().casefold()
            visible_tasks = [
                task
                for task in status_tasks
                if not query
                or any(
                    query in task[field].casefold()
                    for field in (
                        "text",
                        "notes",
                        "completion_note",
                        "due_date",
                        "priority",
                    )
                )
            ]
            visible_tasks = self._sort_tasks(
                visible_tasks, self.task_sort_inputs[view].currentData()
            )
            for task in visible_tasks:
                row = QFrame()
                row.setObjectName("taskRow")
                row_layout = QVBoxLayout(row)
                row_layout.setContentsMargins(12, 8, 8, 8)
                row_layout.setSpacing(6)
                task_line = QHBoxLayout()
                checkbox = QCheckBox()
                checkbox.setAccessibleName(task["text"])
                checkbox.setToolTip(
                    "Reopen task" if task["completed"] else "Mark task complete"
                )
                checkbox.setChecked(task["completed"])
                checkbox.toggled.connect(
                    lambda checked, task_id=task["id"]: self.set_completed(
                        task_id, checked
                    )
                )
                task_line.addWidget(checkbox, alignment=Qt.AlignmentFlag.AlignTop)

                task_label = QLabel()
                safe_text = "<br>".join(
                    html.escape(line) for line in task["text"].splitlines()
                )
                created_at = self._format_created_date(task["created_at"])
                if created_at:
                    safe_text += (
                        f'<span style="color: #98a2b3; font-size: 12px;">'
                        f" · {html.escape(created_at)}</span>"
                    )
                task_label.setTextFormat(Qt.TextFormat.RichText)
                task_label.setText(safe_text)
                task_label.setWordWrap(True)
                task_label.setSizePolicy(
                    QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred
                )
                if task["completed"]:
                    font = QFont(task_label.font())
                    font.setStrikeOut(True)
                    task_label.setFont(font)
                    task_label.setStyleSheet("color: #8791a3;")
                task_line.addWidget(task_label, 1)

                priority_selector = QComboBox()
                priority_selector.setObjectName("taskPriority")
                priority_selector.setAccessibleName(
                    f"Priority for {task['text']}"
                )
                priority_selector.setToolTip("Change task priority")
                priority_selector.addItems(TASK_PRIORITIES)
                priority_selector.setCurrentText(task["priority"])
                self._style_priority_selector(priority_selector, task["priority"])
                priority_selector.currentTextChanged.connect(
                    lambda value, task_id=task["id"], selector=priority_selector:
                    self.update_task_priority(
                        task_id, value, selector
                    )
                )
                task_line.addWidget(
                    priority_selector, alignment=Qt.AlignmentFlag.AlignTop
                )

                if not task["completed"] and self._needs_status_update(task):
                    update_badge = QLabel("Update needed")
                    update_badge.setAccessibleName(
                        f"Status update needed for {task['text']}"
                    )
                    update_badge.setToolTip(
                        "No status note has been added in 3 or more days. "
                        "Use Edit to update the task notes."
                    )
                    update_badge.setStyleSheet(
                        "background: #fff4e5; color: #b54708; "
                        "border: 1px solid #fedf89; border-radius: 10px; "
                        "padding: 3px 8px; font-size: 11px; font-weight: 600;"
                    )
                    task_line.addWidget(
                        update_badge, alignment=Qt.AlignmentFlag.AlignTop
                    )

                edit_button = QPushButton("Edit")
                edit_button.setObjectName("secondary")
                edit_button.setToolTip("Edit task or add notes")
                edit_button.clicked.connect(
                    lambda checked=False, task_id=task["id"]: self.edit_task(task_id)
                )
                task_line.addWidget(edit_button)

                delete_button = QPushButton("×")
                delete_button.setObjectName("secondary")
                delete_button.setFixedWidth(34)
                delete_button.setToolTip("Delete this task")
                delete_button.clicked.connect(
                    lambda checked=False, task_id=task["id"]: self.delete_task(task_id)
                )
                task_line.addWidget(delete_button)
                row_layout.addLayout(task_line)

                if task["due_date"]:
                    due_date_text = (
                        f"Due {self._format_created_date(task['due_date'])}"
                    )
                    due_label = QLabel(due_date_text)
                    due_label.setContentsMargins(28, 0, 40, 0)
                    due_label.setStyleSheet(
                        "color: #b42318; font-size: 12px;"
                        if not task["completed"] and task["due_date"] < date.today().isoformat()
                        else "color: #667085; font-size: 12px;"
                    )
                    row_layout.addWidget(due_label)

                if task["notes"]:
                    self._add_task_note(row_layout, f"Notes: {task['notes']}")
                if task["completed"]:
                    closed_at = task["completed_at"]
                    closure = (
                        f"Closed {closed_at}"
                        if closed_at
                        else "Closed (date unknown)"
                    )
                    if task["completion_note"]:
                        closure += f": {task['completion_note']}"
                    self._add_task_note(row_layout, closure)

                task_layout.insertWidget(task_layout.count() - 1, row)

            if view == "current":
                count = len(visible_tasks)
                if query:
                    summary.setText(f"{count} of {len(status_tasks)} current tasks match")
                else:
                    summary.setText(
                        f"{count} remaining · {len(self.tasks)} total"
                        if count
                        else "Nothing on the list yet. Add a task below."
                    )
            else:
                count = len(visible_tasks)
                if query:
                    summary.setText(
                        f"{count} of {len(status_tasks)} historical tasks match"
                    )
                else:
                    summary.setText(
                        f"{count} historical task{'s' if count != 1 else ''}"
                        if count
                        else "No historical tasks yet. Completed tasks will appear here."
                    )

    @staticmethod
    def _sort_tasks(
        tasks: list[Task], sort_mode: str | None
    ) -> list[Task]:
        if sort_mode == "priority_desc":
            priority_order = {"High": 0, "Normal": 1, "Low": 2}
            return sorted(tasks, key=lambda task: priority_order[task["priority"]])
        if sort_mode == "priority_asc":
            priority_order = {"Low": 0, "Normal": 1, "High": 2}
            return sorted(tasks, key=lambda task: priority_order[task["priority"]])
        if sort_mode not in {"created_asc", "created_desc"}:
            return tasks

        dated_tasks = []
        undated_tasks = []
        for task in tasks:
            try:
                date.fromisoformat(task["created_at"])
            except ValueError:
                undated_tasks.append(task)
            else:
                dated_tasks.append(task)
        dated_tasks.sort(
            key=lambda task: date.fromisoformat(task["created_at"]),
            reverse=sort_mode == "created_desc",
        )
        return dated_tasks + undated_tasks

    @staticmethod
    def _format_created_date(created_at: str) -> str:
        if not created_at:
            return ""
        try:
            return date.fromisoformat(created_at).strftime("%b %d, %Y").replace(
                " 0", " "
            )
        except ValueError:
            return created_at

    @staticmethod
    def _needs_status_update(task: Task, today: date | None = None) -> bool:
        activity_date = (
            task["notes_updated_at"]
            if task["notes"] and task["notes_updated_at"]
            else task["created_at"]
        )
        if not activity_date:
            return False
        try:
            last_activity = date.fromisoformat(activity_date)
        except ValueError:
            return False
        return ((today or date.today()) - last_activity).days >= 3

    @staticmethod
    def _style_priority_selector(selector: QComboBox, priority: str) -> None:
        priority_colors = {
            "Low": "#027a48",
            "Normal": "#667085",
            "High": "#b42318",
        }
        selector.setStyleSheet(
            f"QComboBox {{ color: {priority_colors[priority]}; "
            "font-size: 12px; font-weight: 600; }"
        )

    @staticmethod
    def _add_task_note(layout: QVBoxLayout, text: str) -> None:
        notes_layout = QHBoxLayout()
        notes_layout.setContentsMargins(28, 0, 40, 0)
        notes_label = QLabel(text)
        notes_label.setWordWrap(True)
        notes_label.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextSelectableByMouse
        )
        notes_label.setStyleSheet("color: #667085; font-size: 12px;")
        notes_layout.addWidget(notes_label)
        layout.addLayout(notes_layout)

    def add_tasks(self) -> None:
        names = parse_tasks(self.input.toPlainText())
        if not names:
            return
        previous_tasks = self.tasks
        self.tasks = self.tasks + [
            {
                "id": uuid.uuid4().hex,
                "text": name,
                "completed": False,
                "notes": "",
                "notes_updated_at": "",
                "completion_note": "",
                "completed_at": "",
                "created_at": date.today().isoformat(),
                "due_date": "",
                "priority": "Normal",
            }
            for name in names
        ]
        if self.save_tasks():
            self.input.clear()
            self.tabs.setCurrentIndex(0)
            self.render_tasks()
        else:
            self.tasks = previous_tasks

    def set_completed(self, task_id: str, completed: bool) -> None:
        task = next((item for item in self.tasks if item["id"] == task_id), None)
        if task is None:
            return

        completion_note = ""
        if completed:
            dialog = CompletionNoteDialog(task["text"], self)
            if dialog.exec() != QDialog.DialogCode.Accepted:
                self.render_tasks()
                return
            completion_note = dialog.note()

        previous_tasks = [task.copy() for task in self.tasks]
        task["completed"] = completed
        task["completion_note"] = completion_note if completed else ""
        task["completed_at"] = date.today().isoformat() if completed else ""
        if self.save_tasks():
            self.render_tasks()
        else:
            self.tasks = previous_tasks
            self.render_tasks()

    def edit_task(self, task_id: str) -> None:
        task = next((task for task in self.tasks if task["id"] == task_id), None)
        if task is None:
            return

        dialog = TaskEditorDialog(
            task["text"],
            task["notes"],
            task["due_date"],
            task["priority"],
            self,
        )
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return

        text, notes, due_date, priority = dialog.values()
        if not text:
            QMessageBox.warning(self, "Task cannot be empty", "Enter a task name.")
            return

        previous_tasks = [item.copy() for item in self.tasks]
        if notes != task["notes"]:
            task["notes_updated_at"] = date.today().isoformat() if notes else ""
        task["text"] = text
        task["notes"] = notes
        task["due_date"] = due_date
        task["priority"] = priority
        if self.save_tasks():
            self.render_tasks()
        else:
            self.tasks = previous_tasks

    def update_task_priority(
        self, task_id: str, priority: str, selector: QComboBox
    ) -> None:
        if priority not in TASK_PRIORITIES:
            return
        task = next((item for item in self.tasks if item["id"] == task_id), None)
        if task is None or task["priority"] == priority:
            return

        previous = task["priority"]
        task["priority"] = priority
        self._style_priority_selector(selector, priority)
        if self.save_tasks():
            self.render_tasks()
            return

        task["priority"] = previous
        blocker = QSignalBlocker(selector)
        selector.setCurrentText(previous)
        del blocker
        self._style_priority_selector(selector, previous)

    def delete_task(self, task_id: str) -> None:
        previous_tasks = self.tasks
        self.tasks = [task for task in self.tasks if task["id"] != task_id]
        if self.save_tasks():
            self.render_tasks()
        else:
            self.tasks = previous_tasks

    def remove_completed(self) -> None:
        previous_tasks = self.tasks
        self.tasks = [task for task in self.tasks if not task["completed"]]
        if self.tasks == previous_tasks:
            return
        if self.save_tasks():
            self.render_tasks()
        else:
            self.tasks = previous_tasks

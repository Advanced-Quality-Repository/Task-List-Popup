"""GUI regression tests for task_window.py and task_workflows.py.

unittest discovery calls these tests; they exercise TaskListWindow behavior,
task dialogs, task workflows, and storage integration without starting the app.
"""

import os
import tempfile
import unittest
from datetime import date, timedelta
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PyQt6.QtCore import QDate, QPoint, Qt
from PyQt6.QtTest import QTest
from PyQt6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QGridLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QRadioButton,
    QScrollArea,
    QTableWidgetItem,
    QToolButton,
)

from task_list import (
    CompletionNoteDialog,
    TaskEditorDialog,
    TaskListWindow,
    acquire_instance_lock,
)
from excel_export import ExportResult
from task_storage import (
    PROGRAM_MILESTONES,
    PROGRAM_TABLE_FIELDS,
    ProgramStore,
    TaskStore,
)


class TaskListWindowTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def test_completing_task_records_closure_and_moves_it_to_history(self):
        with tempfile.TemporaryDirectory() as directory:
            store = TaskStore(Path(directory) / "tasks.json")
            store.save(
                [
                    {
                        "id": "abc123",
                        "text": "Finish notes",
                        "completed": False,
                        "notes": "",
                        "notes_updated_at": "",
                        "completion_note": "",
                        "completed_at": "",
                        "created_at": "",
                        "due_date": "",
                        "priority": "Normal",
                    }
                ]
            )
            window = TaskListWindow(store)
            self.addCleanup(window.close)

            self.assertEqual(window.tabs.currentIndex(), 0)
            self.assertEqual(window.task_views["current"][1].count(), 2)
            self.assertEqual(window.task_views["history"][1].count(), 1)
            self.assertEqual(len(window.findChildren(QScrollArea)), 2)

            with (
                patch.object(
                    CompletionNoteDialog,
                    "exec",
                    return_value=QDialog.DialogCode.Accepted,
                ),
                patch.object(CompletionNoteDialog, "note", return_value="Sent the update"),
            ):
                window.set_completed("abc123", True)

            saved_task = store.load()[0]
            self.assertTrue(saved_task["completed"])
            self.assertEqual(saved_task["completion_note"], "Sent the update")
            self.assertEqual(saved_task["completed_at"], date.today().isoformat())
            self.assertEqual(window.task_views["current"][1].count(), 1)
            self.assertEqual(window.task_views["history"][1].count(), 2)
            self.assertTrue(
                any(
                    label.text() == f"Closed {date.today().isoformat()}: Sent the update"
                    for label in window.findChildren(QLabel)
                )
            )

    def test_new_tasks_store_creation_date_and_display_it(self):
        with tempfile.TemporaryDirectory() as directory:
            store = TaskStore(Path(directory) / "tasks.json")
            window = TaskListWindow(store)
            self.addCleanup(window.close)
            window.input.setPlainText("First task\nSecond task")

            window.add_tasks()

            tasks = store.load()
            self.assertEqual(
                [task["created_at"] for task in tasks],
                [date.today().isoformat(), date.today().isoformat()],
            )
            self.assertEqual(
                [task["priority"] for task in tasks], ["Normal", "Normal"]
            )
            self.assertEqual([task["due_date"] for task in tasks], ["", ""])
            self.assertEqual([task["notes_updated_at"] for task in tasks], ["", ""])
            self.assertEqual(window.task_views["current"][1].count(), 3)
            self.assertTrue(
                any(
                    window._format_created_date(date.today().isoformat())
                    in label.text()
                    for label in window.findChildren(QLabel)
                )
            )

    def test_task_search_is_separate_for_current_and_history(self):
        with tempfile.TemporaryDirectory() as directory:
            store = TaskStore(Path(directory) / "tasks.json")
            store.save(
                [
                    {
                        "id": "current-1",
                        "text": "Inspect fixture",
                        "completed": False,
                        "notes": "Pump assembly",
                        "completion_note": "",
                        "completed_at": "",
                        "created_at": "",
                    },
                    {
                        "id": "current-2",
                        "text": "Review drawings",
                        "completed": False,
                        "notes": "",
                        "completion_note": "",
                        "completed_at": "",
                        "created_at": "",
                    },
                    {
                        "id": "history-1",
                        "text": "Order pump",
                        "completed": True,
                        "notes": "",
                        "completion_note": "Delivered",
                        "completed_at": "2026-12-01",
                        "created_at": "",
                    },
                ]
            )
            window = TaskListWindow(store)
            self.addCleanup(window.close)

            window.task_search_inputs["current"].setText("pump")
            self.assertEqual(window.task_views["current"][1].count(), 2)
            self.assertEqual(window.task_views["history"][1].count(), 2)
            self.assertIn(
                "1 of 2 current tasks match",
                window.task_views["current"][0].text(),
            )

            window.task_search_inputs["history"].setText("delivered")
            self.assertEqual(window.task_views["history"][1].count(), 2)
            self.assertEqual(window.task_views["current"][1].count(), 2)
            self.assertIn(
                "1 of 1 historical tasks match",
                window.task_views["history"][0].text(),
            )

    def test_task_sort_orders_priority_and_creation_age_without_changing_saved_order(self):
        with tempfile.TemporaryDirectory() as directory:
            store = TaskStore(Path(directory) / "tasks.json")
            tasks = [
                {
                    "id": "current-old",
                    "text": "Current old",
                    "completed": False,
                    "notes": "",
                    "completion_note": "",
                    "completed_at": "",
                    "created_at": "2026-11-20",
                    "due_date": "",
                    "priority": "Normal",
                },
                {
                    "id": "current-new",
                    "text": "Current new",
                    "completed": False,
                    "notes": "",
                    "completion_note": "",
                    "completed_at": "",
                    "created_at": "2026-12-02",
                    "due_date": "",
                    "priority": "High",
                },
                {
                    "id": "current-mid",
                    "text": "Current mid",
                    "completed": False,
                    "notes": "",
                    "completion_note": "",
                    "completed_at": "",
                    "created_at": "2026-11-25",
                    "due_date": "",
                    "priority": "Low",
                },
                {
                    "id": "current-undated",
                    "text": "Current undated",
                    "completed": False,
                    "notes": "",
                    "completion_note": "",
                    "completed_at": "",
                    "created_at": "",
                    "due_date": "",
                    "priority": "Normal",
                },
                {
                    "id": "history-old",
                    "text": "History old",
                    "completed": True,
                    "notes": "",
                    "completion_note": "",
                    "completed_at": "2026-11-21",
                    "created_at": "2026-10-10",
                    "due_date": "",
                    "priority": "Low",
                },
                {
                    "id": "history-new",
                    "text": "History new",
                    "completed": True,
                    "notes": "",
                    "completion_note": "",
                    "completed_at": "2026-12-02",
                    "created_at": "2026-12-01",
                    "due_date": "",
                    "priority": "High",
                },
            ]
            store.save(tasks)
            window = TaskListWindow(store)
            self.addCleanup(window.close)

            def task_names(view):
                task_layout = window.task_views[view][1]
                return [
                    task_layout.itemAt(index).widget()
                    .findChild(QCheckBox)
                    .accessibleName()
                    for index in range(task_layout.count() - 1)
                ]

            self.assertEqual(
                task_names("current"),
                ["Current old", "Current new", "Current mid", "Current undated"],
            )
            window.task_sort_inputs["current"].setCurrentText(
                "Priority: High to Low"
            )
            self.assertEqual(
                task_names("current"),
                ["Current new", "Current old", "Current undated", "Current mid"],
            )
            window.task_sort_inputs["current"].setCurrentText(
                "Priority: Low to High"
            )
            self.assertEqual(
                task_names("current"),
                ["Current mid", "Current old", "Current undated", "Current new"],
            )
            window.task_sort_inputs["current"].setCurrentText("Oldest first")
            self.assertEqual(
                task_names("current"),
                ["Current old", "Current mid", "Current new", "Current undated"],
            )
            window.task_sort_inputs["current"].setCurrentText("Newest first")
            self.assertEqual(
                task_names("current"),
                ["Current new", "Current mid", "Current old", "Current undated"],
            )
            window.task_sort_inputs["history"].setCurrentText(
                "Priority: High to Low"
            )
            self.assertEqual(task_names("history"), ["History new", "History old"])
            self.assertEqual(
                [task["text"] for task in store.load()],
                [task["text"] for task in tasks],
            )

    def test_task_edit_saves_optional_due_date_and_priority(self):
        with tempfile.TemporaryDirectory() as directory:
            store = TaskStore(Path(directory) / "tasks.json")
            window = TaskListWindow(store)
            self.addCleanup(window.close)
            window.input.setPlainText("Calibrate gage")
            window.add_tasks()
            task = store.load()[0]

            with (
                patch.object(
                    TaskEditorDialog,
                    "exec",
                    return_value=QDialog.DialogCode.Accepted,
                ),
                patch.object(
                    TaskEditorDialog,
                    "values",
                    return_value=(
                        "Calibrate gage",
                        "Use the reference standard.",
                        "2026-12-10",
                        "High",
                    ),
                ),
            ):
                window.edit_task(task["id"])

            saved_task = store.load()[0]
            self.assertEqual(saved_task["due_date"], "2026-12-10")
            self.assertEqual(saved_task["priority"], "High")
            self.assertEqual(saved_task["notes"], "Use the reference standard.")
            self.assertEqual(window.save_status_label.text(), "Saved")
            self.assertTrue(
                any(
                    selector.currentText() == "High"
                    for selector in window.findChildren(
                        QComboBox, "taskPriority"
                    )
                )
            )
            self.assertTrue(
                any(
                    label.text().startswith("Due ")
                    for label in window.findChildren(QLabel)
                )
            )
            self.assertEqual(saved_task["notes_updated_at"], date.today().isoformat())

    def test_status_update_badge_appears_at_three_days_and_note_refreshes_it(self):
        today = date.today()
        three_days_ago = (today - timedelta(days=3)).isoformat()
        two_days_ago = (today - timedelta(days=2)).isoformat()
        with tempfile.TemporaryDirectory() as directory:
            store = TaskStore(Path(directory) / "tasks.json")
            store.save(
                [
                    {
                        "id": "stale-task",
                        "text": "Review fixture",
                        "completed": False,
                        "notes": "",
                        "notes_updated_at": "",
                        "completion_note": "",
                        "completed_at": "",
                        "created_at": three_days_ago,
                        "due_date": "",
                        "priority": "Normal",
                    },
                    {
                        "id": "recent-task",
                        "text": "Recent task",
                        "completed": False,
                        "notes": "Updated recently",
                        "notes_updated_at": two_days_ago,
                        "completion_note": "",
                        "completed_at": "",
                        "created_at": "2026-12-01",
                        "due_date": "",
                        "priority": "Normal",
                    },
                ]
            )
            window = TaskListWindow(store)
            self.addCleanup(window.close)

            badges = window.findChildren(QLabel)
            self.assertTrue(
                any(
                    label.accessibleName()
                    == "Status update needed for Review fixture"
                    for label in badges
                )
            )
            self.assertFalse(
                any(
                    label.accessibleName()
                    == "Status update needed for Recent task"
                    for label in badges
                )
            )
            self.assertFalse(
                window._needs_status_update(
                    {
                        **store.load()[0],
                        "created_at": two_days_ago,
                    },
                    today,
                )
            )
            self.assertTrue(
                window._needs_status_update(
                    {
                        **store.load()[0],
                        "created_at": three_days_ago,
                    },
                    today,
                )
            )

            with (
                patch.object(
                    TaskEditorDialog,
                    "exec",
                    return_value=QDialog.DialogCode.Accepted,
                ),
                patch.object(
                    TaskEditorDialog,
                    "values",
                    return_value=(
                        "Review fixture",
                        "Checked the latest file.",
                        "",
                        "Normal",
                    ),
                ),
            ):
                window.edit_task("stale-task")

            saved_task = store.load()[0]
            self.assertEqual(saved_task["notes_updated_at"], date.today().isoformat())
            self.assertFalse(window._needs_status_update(saved_task))

    def test_priority_dropdown_saves_immediately_and_reloads(self):
        with tempfile.TemporaryDirectory() as directory:
            store = TaskStore(Path(directory) / "tasks.json")
            window = TaskListWindow(store)
            self.addCleanup(window.close)
            window.input.setPlainText("Review fixture")
            window.add_tasks()

            selector = window.findChild(QComboBox, "taskPriority")
            self.assertIsNotNone(selector)
            selector.setCurrentText("High")

            self.assertEqual(store.load()[0]["priority"], "High")
            self.assertEqual(window.save_status_label.text(), "Saved")
            reloaded = TaskListWindow(TaskStore(store.path))
            self.addCleanup(reloaded.close)
            reloaded_selector = reloaded.findChild(QComboBox, "taskPriority")
            self.assertIsNotNone(reloaded_selector)
            self.assertEqual(reloaded_selector.currentText(), "High")

    def test_task_editor_can_clear_due_date_and_select_priority(self):
        dialog = TaskEditorDialog("Task", "")
        self.addCleanup(dialog.close)
        self.assertEqual(dialog.values(), ("Task", "", "", "Normal"))

        dialog.due_date_enabled.setChecked(True)
        dialog.due_date_input.setDate(QDate(2026, 12, 10))
        dialog.priority_input.setCurrentText("High")
        self.assertEqual(dialog.values(), ("Task", "", "2026-12-10", "High"))

        dialog.due_date_enabled.setChecked(False)
        self.assertEqual(dialog.values(), ("Task", "", "", "High"))

    def test_only_one_instance_lock_can_be_acquired(self):
        with tempfile.TemporaryDirectory() as directory:
            lock_path = Path(directory) / "nested" / "task_list.lock"
            locks = []
            try:
                first_lock = acquire_instance_lock(lock_path)
                self.assertIsNotNone(first_lock)
                if first_lock is None:
                    return
                locks.append(first_lock)

                self.assertIsNone(acquire_instance_lock(lock_path))

                first_lock.unlock()
                second_lock = acquire_instance_lock(lock_path)
                self.assertIsNotNone(second_lock)
                if second_lock is not None:
                    locks.append(second_lock)
            finally:
                for lock in locks:
                    lock.unlock()

    def test_program_details_and_milestone_dates_are_saved_and_previewed(self):
        with tempfile.TemporaryDirectory() as directory:
            task_store = TaskStore(Path(directory) / "tasks.json")
            program_store = ProgramStore(Path(directory) / "programs.json")
            window = TaskListWindow(task_store, program_store=program_store)
            self.addCleanup(window.close)

            add_button = next(
                button
                for button in window.findChildren(QPushButton)
                if button.text() == "Add Program"
            )
            with patch(
                "program_management.QInputDialog.getText",
                return_value=("BT1XL-2 FC MCM", True),
            ):
                QTest.mouseClick(add_button, Qt.MouseButton.LeftButton)
            program = program_store.load()[0]
            controls = window.program_controls[program["id"]]
            draft_id = window.program_drafts[program["id"]]["id"]
            self.assertEqual(window.tabs.count(), 3)
            self.assertEqual(window.program_tabs.tabText(0), "BT1XL-2 FC MCM")
            info_grid = window.findChild(
                QGridLayout, f"program-info-{program['id']}-{draft_id}"
            )
            math_position = info_grid.getItemPosition(
                info_grid.indexOf(
                    next(
                        label
                        for label in window.findChildren(QLabel)
                        if label.text() == "Math:"
                    )
                )
            )
            gdt_position = info_grid.getItemPosition(
                info_grid.indexOf(
                    next(
                        label
                        for label in window.findChildren(QLabel)
                        if label.text() == "GD&T#:"
                    )
                )
            )
            self.assertEqual(math_position[:2], (0, 2))
            self.assertEqual(gdt_position[:2], (1, 2))
            self.assertEqual(
                [controls["Homeline"].itemText(i) for i in range(1, 6)],
                ["ADR", "ALZ", "BLF", "IMO1", "IMO3"],
            )
            controls["Gage"].setText("GAGE-001")
            controls["Type"].setText("FC")
            controls["Math"].setText("MCM")
            controls["GD&T#"].setText("GD-123")
            controls["Homeline"].setCurrentText("ADR")
            controls["notes"].setPlainText("Confirm the updated datum layout.")
            radio = controls["milestone:RFQ"]
            concept_radio = controls["milestone:Concept"]
            sla_ordered_radio = controls["milestone:SLA Ordered"]
            self.assertIsInstance(radio, QRadioButton)
            self.assertIsInstance(concept_radio, QRadioButton)
            self.assertIsInstance(sla_ordered_radio, QRadioButton)
            QTest.mouseClick(radio, Qt.MouseButton.LeftButton)
            QTest.mouseClick(concept_radio, Qt.MouseButton.LeftButton)
            QTest.mouseClick(sla_ordered_radio, Qt.MouseButton.LeftButton)
            self.assertEqual(program_store.load()[0]["gages"], [])
            QTest.mouseClick(controls["add_gage"], Qt.MouseButton.LeftButton)
            controls = window.program_controls[program["id"]]
            radio = controls["milestone:RFQ"]
            concept_radio = controls["milestone:Concept"]
            sla_ordered_radio = controls["milestone:SLA Ordered"]

            saved_program = program_store.load()[0]
            saved_gage = saved_program["gages"][0]
            self.assertEqual(saved_gage["info"]["Type"], "FC")
            self.assertEqual(saved_gage["info"]["Math"], "MCM")
            self.assertEqual(saved_gage["info"]["GD&T#"], "GD-123")
            self.assertEqual(saved_gage["info"]["Homeline"], "ADR")
            self.assertEqual(
                saved_gage["notes"], "Confirm the updated datum layout."
            )
            self.assertEqual(saved_gage["milestones"]["RFQ"], date.today().isoformat())
            self.assertEqual(
                saved_gage["milestones"]["Concept"], date.today().isoformat()
            )
            self.assertEqual(
                saved_gage["milestones"]["SLA Ordered"], date.today().isoformat()
            )
            self.assertTrue(radio.isChecked())
            self.assertTrue(sla_ordered_radio.isChecked())
            self.assertEqual(window.program_table.rowCount(), 1)
            self.assertEqual(window.program_table.item(0, 0).text(), "BT1XL-2 FC MCM")
            self.assertEqual(window.program_table.item(0, 1).text(), "FC")
            self.assertEqual(window.program_table.item(0, 2).text(), "MCM")
            self.assertEqual(window.program_table.item(0, 3).text(), "GD-123")
            self.assertEqual(window.program_table.item(0, 5).text(), "ADR")
            self.assertEqual(
                window.program_table.item(0, 9).text(), date.today().isoformat()
            )
            self.assertEqual(
                window.program_table.item(0, 10).text(), date.today().isoformat()
            )
            sla_ordered_column = len(PROGRAM_TABLE_FIELDS) + PROGRAM_MILESTONES.index(
                "SLA Ordered"
            )
            self.assertEqual(
                window.program_table.item(0, sla_ordered_column).text(),
                date.today().isoformat(),
            )
            self.assertFalse(
                window.program_table.item(0, 1).flags()
                & Qt.ItemFlag.ItemIsEditable
            )
            rfq_date_cell = window.program_table.item(0, 9)
            self.assertTrue(rfq_date_cell.flags() & Qt.ItemFlag.ItemIsEditable)
            rfq_date_cell.setText("2026-11-30")
            self.assertEqual(
                program_store.load()[0]["gages"][0]["milestones"]["RFQ"],
                "2026-11-30",
            )
            self.assertTrue(radio.isChecked())
            with patch("program_management.QMessageBox.warning") as warning:
                rfq_date_cell.setText("not a date")
            warning.assert_called_once()
            self.assertEqual(rfq_date_cell.text(), "2026-11-30")
            window.program_table.item(0, 10).setText("")
            self.assertFalse(concept_radio.isChecked())

            saved_program = program_store.load()[0]
            saved_gage = saved_program["gages"][0]
            self.assertEqual(saved_gage["milestones"]["RFQ"], "2026-11-30")
            self.assertEqual(saved_gage["milestones"]["Concept"], "")
            reloaded = TaskListWindow(
                task_store, program_store=ProgramStore(program_store.path)
            )
            self.addCleanup(reloaded.close)
            self.assertEqual(reloaded.programs, [saved_program])
            reloaded.add_program("Second program")
            second = reloaded.programs[1]
            self.assertTrue(
                all(
                    not value
                    for value in reloaded.program_drafts[second["id"]]["info"].values()
                )
            )
            self.assertTrue(
                all(
                    not value
                    for value in reloaded.program_drafts[second["id"]][
                        "milestones"
                    ].values()
                )
            )
            self.assertEqual(reloaded.program_table.rowCount(), 0)

    def test_write_to_excel_button_uses_the_exporter(self):
        with tempfile.TemporaryDirectory() as directory:
            window = TaskListWindow(
                TaskStore(Path(directory) / "tasks.json"),
                program_store=ProgramStore(Path(directory) / "programs.json"),
            )
            self.addCleanup(window.close)
            button = next(
                button
                for button in window.findChildren(QPushButton)
                if button.text() == "Write to Excel"
            )

            with (
                patch(
                    "program_management.export_programs_to_open_excel",
                    return_value=ExportResult(2, "Book2.xlsx"),
                ) as export,
                patch.object(QMessageBox, "information") as information,
            ):
                QTest.mouseClick(button, Qt.MouseButton.LeftButton)

            export.assert_called_once_with(window.programs)
            information.assert_called_once()
            self.assertIn("Book2.xlsx", information.call_args.args[2])

    def test_program_preview_keeps_identifier_columns_visible_when_scrolling(self):
        with tempfile.TemporaryDirectory() as directory:
            window = TaskListWindow(
                TaskStore(Path(directory) / "tasks.json"),
                program_store=ProgramStore(Path(directory) / "programs.json"),
            )
            self.addCleanup(window.close)
            window.resize(980, 780)
            window.show()
            window.tabs.setCurrentIndex(2)
            self.app.processEvents()

            table = window.program_table
            frozen = window.frozen_program_table
            initial_x = frozen.x()
            self.assertTrue(table.isColumnHidden(0))
            self.assertTrue(table.isColumnHidden(1))
            self.assertFalse(frozen.isColumnHidden(0))
            self.assertFalse(frozen.isColumnHidden(1))
            self.assertTrue(frozen.isColumnHidden(2))
            self.assertGreater(table.horizontalScrollBar().maximum(), 0)
            self.assertGreater(frozen.width(), 0)

            table.horizontalScrollBar().setValue(
                table.horizontalScrollBar().maximum()
            )
            self.app.processEvents()

            self.assertGreater(table.horizontalScrollBar().value(), 0)
            self.assertEqual(frozen.x(), initial_x)
            self.assertEqual(frozen.model(), table.model())

    def test_program_preview_header_button_freezes_through_selected_column(self):
        with tempfile.TemporaryDirectory() as directory:
            window = TaskListWindow(
                TaskStore(Path(directory) / "tasks.json"),
                program_store=ProgramStore(Path(directory) / "programs.json"),
            )
            self.addCleanup(window.close)
            window.resize(1200, 850)
            window.show()
            window.tabs.setCurrentIndex(2)
            self.app.processEvents()

            table = window.program_table
            frozen = window.frozen_program_table
            table.setRowCount(1)
            table.setItem(0, 0, QTableWidgetItem("Visible program"))
            gage_column = next(
                index
                for index, (label, _field) in enumerate(PROGRAM_TABLE_FIELDS)
                if label == "Gage"
            )
            table.setItem(0, gage_column, QTableWidgetItem("GAGE-001"))
            self.app.processEvents()
            button = table.horizontalHeader().findChild(
                QToolButton, f"freezeColumnButton_{gage_column}"
            )
            self.assertIsNotNone(button)
            self.assertTrue(button.isVisible())

            QTest.mouseClick(button, Qt.MouseButton.LeftButton)
            self.app.processEvents()

            self.assertEqual(table.frozen_columns, gage_column + 1)
            self.assertTrue(button.isChecked())
            for column in range(gage_column + 1):
                self.assertTrue(table.isColumnHidden(column))
                self.assertFalse(frozen.isColumnHidden(column))
            self.assertGreater(frozen.width(), 0)
            self.assertEqual(
                frozen.model().index(0, 0).data(), "Visible program"
            )
            self.assertEqual(
                frozen.model().index(0, gage_column).data(), "GAGE-001"
            )
            initial_x = frozen.x()
            table.horizontalScrollBar().setValue(
                table.horizontalScrollBar().maximum()
            )
            self.app.processEvents()
            self.assertEqual(frozen.x(), initial_x)
            self.assertTrue(
                frozen.visualRect(
                    frozen.model().index(0, gage_column)
                ).isValid()
            )

            unfreeze_button = frozen.horizontalHeader().findChild(
                QToolButton, f"freezeColumnButton_{gage_column}"
            )
            self.assertTrue(unfreeze_button.isVisible())
            QTest.mouseClick(unfreeze_button, Qt.MouseButton.LeftButton)
            self.app.processEvents()

            self.assertEqual(table.frozen_columns, gage_column)
            self.assertFalse(table.isColumnHidden(gage_column))
            self.assertTrue(frozen.isColumnHidden(gage_column))

    def test_preview_lists_each_gage_and_updates_dates_by_row(self):
        with tempfile.TemporaryDirectory() as directory:
            store = TaskStore(Path(directory) / "tasks.json")
            program_store = ProgramStore(Path(directory) / "programs.json")
            window = TaskListWindow(store, program_store=program_store)
            self.addCleanup(window.close)

            window.add_program("Multi-gage program")
            program = window.programs[0]
            program_id = program["id"]
            controls = window.program_controls[program_id]
            controls["Gage"].setText("Gage 1")
            controls["Math"].setText("First math")
            controls["notes"].setPlainText("Notes for gage one")
            QTest.mouseClick(controls["add_gage"], Qt.MouseButton.LeftButton)

            window.new_gage(program_id)
            controls = window.program_controls[program_id]
            controls["Gage"].setText("Gage 2")
            controls["Math"].setText("Second math")
            controls["notes"].setPlainText("Notes for gage two")
            self.assertEqual(window.program_table.rowCount(), 1)
            QTest.mouseClick(controls["add_gage"], Qt.MouseButton.LeftButton)

            self.assertEqual(window.program_table.rowCount(), 2)
            self.assertEqual(window.program_table.item(1, 2).text(), "Second math")
            self.assertEqual(window.program_table.item(1, 4).text(), "Gage 2")

            selector = controls["selector"]
            selector.setCurrentIndex(0)
            self.assertEqual(window.program_table.rowCount(), 2)
            self.assertEqual(window.program_table.item(0, 2).text(), "First math")
            self.assertEqual(window.program_table.item(0, 4).text(), "Gage 1")
            self.assertEqual(
                window.program_controls[program_id]["notes"].toPlainText(),
                "Notes for gage one",
            )
            window.program_table.item(1, 9).setText("2026-11-28")
            saved_program = program_store.load()[0]
            self.assertEqual(
                saved_program["gages"][1]["milestones"]["RFQ"], "2026-11-28"
            )
            self.assertFalse(
                window.program_controls[program_id]["milestone:RFQ"].isChecked()
            )

            controls["selector"].setCurrentIndex(1)
            self.assertTrue(
                window.program_controls[program_id]["milestone:RFQ"].isChecked()
            )
            saved_program = program_store.load()[0]
            self.assertEqual(
                saved_program["selected_gage_id"],
                saved_program["gages"][1]["id"],
            )
            self.assertEqual(
                [gage["info"]["Math"] for gage in saved_program["gages"]],
                ["First math", "Second math"],
            )

    def test_clicking_column_header_sorts_and_keeps_edits_mapped_to_gage(self):
        with tempfile.TemporaryDirectory() as directory:
            program_store = ProgramStore(Path(directory) / "programs.json")
            window = TaskListWindow(
                TaskStore(Path(directory) / "tasks.json"),
                program_store=program_store,
            )
            self.addCleanup(window.close)
            window.add_program("Program")
            program_id = window.programs[0]["id"]

            for name in ("Zulu", "Alpha"):
                if name != "Zulu":
                    window.new_gage(program_id)
                controls = window.program_controls[program_id]
                controls["Gage"].setText(name)
                QTest.mouseClick(controls["add_gage"], Qt.MouseButton.LeftButton)

            self.assertEqual(window.program_table.item(0, 4).text(), "Zulu")
            header = window.program_table.horizontalHeader()
            x = header.sectionViewportPosition(4) + header.sectionSize(4) // 2
            QTest.mouseClick(
                header.viewport(),
                Qt.MouseButton.LeftButton,
                pos=QPoint(x, header.height() // 2),
            )

            self.assertEqual(window.program_table.item(0, 4).text(), "Alpha")
            self.assertEqual(window.program_table.item(1, 4).text(), "Zulu")
            window.program_table.item(0, 9).setText("2026-12-01")
            saved_gages = program_store.load()[0]["gages"]
            alpha = next(gage for gage in saved_gages if gage["info"]["Gage"] == "Alpha")
            zulu = next(gage for gage in saved_gages if gage["info"]["Gage"] == "Zulu")
            self.assertEqual(alpha["milestones"]["RFQ"], "2026-12-01")
            self.assertEqual(zulu["milestones"]["RFQ"], "")

    def test_program_search_finds_gages_across_programs_and_edits_correct_row(self):
        with tempfile.TemporaryDirectory() as directory:
            program_store = ProgramStore(Path(directory) / "programs.json")
            window = TaskListWindow(
                TaskStore(Path(directory) / "tasks.json"),
                program_store=program_store,
            )
            self.addCleanup(window.close)

            window.add_program("Program Alpha")
            alpha_id = window.programs[0]["id"]
            controls = window.program_controls[alpha_id]
            controls["Gage"].setText("GAGE-001")
            controls["Type"].setText("Floor Console")
            controls["Supplier"].setText("Supplier One")
            controls["Gage#"].setText("1001")
            QTest.mouseClick(controls["add_gage"], Qt.MouseButton.LeftButton)

            window.add_program("Program Beta")
            beta_id = window.programs[1]["id"]
            controls = window.program_controls[beta_id]
            controls["Gage"].setText("GAGE-002")
            controls["Type"].setText("Center Console")
            controls["Supplier"].setText("Supplier Two")
            controls["Gage#"].setText("2002")
            QTest.mouseClick(controls["add_gage"], Qt.MouseButton.LeftButton)

            for query in (
                "Program Beta",
                "center console",
                "supplier two",
                "GAGE-002",
                "2002",
            ):
                window.program_search.setText(query)
                visible_rows = [
                    row
                    for row in range(window.program_table.rowCount())
                    if not window.program_table.isRowHidden(row)
                ]
                self.assertEqual(len(visible_rows), 1)
                row = visible_rows[0]
                self.assertEqual(
                    window.program_table.item(row, 0).text(), "Program Beta"
                )
                self.assertEqual(window.program_table.item(row, 4).text(), "GAGE-002")

            header = window.program_table.horizontalHeader()
            x = header.sectionViewportPosition(4) + header.sectionSize(4) // 2
            QTest.mouseClick(
                header.viewport(),
                Qt.MouseButton.LeftButton,
                pos=QPoint(x, header.height() // 2),
            )
            visible_rows = [
                row
                for row in range(window.program_table.rowCount())
                if not window.program_table.isRowHidden(row)
            ]
            self.assertEqual(len(visible_rows), 1)
            row = visible_rows[0]
            self.assertEqual(window.program_table.item(row, 4).text(), "GAGE-002")

            window.program_table.item(row, 9).setText("2026-12-15")
            saved_programs = program_store.load()
            beta = next(program for program in saved_programs if program["id"] == beta_id)
            alpha = next(program for program in saved_programs if program["id"] == alpha_id)
            self.assertEqual(beta["gages"][0]["milestones"]["RFQ"], "2026-12-15")
            self.assertEqual(alpha["gages"][0]["milestones"]["RFQ"], "")
            window.program_table.selectRow(row)
            with patch(
                "program_management.QMessageBox.question",
                return_value=QMessageBox.StandardButton.Yes,
            ):
                QTest.mouseClick(
                    window.delete_gage_button, Qt.MouseButton.LeftButton
                )
            saved_programs = program_store.load()
            beta = next(program for program in saved_programs if program["id"] == beta_id)
            alpha = next(program for program in saved_programs if program["id"] == alpha_id)
            self.assertEqual(beta["gages"], [])
            self.assertEqual(len(alpha["gages"]), 1)
            self.assertTrue(window.undo_gage_button.isEnabled())

    def test_add_gage_requires_a_name_and_saves_the_draft(self):
        with tempfile.TemporaryDirectory() as directory:
            store = TaskStore(Path(directory) / "tasks.json")
            program_store = ProgramStore(Path(directory) / "programs.json")
            window = TaskListWindow(store, program_store=program_store)
            self.addCleanup(window.close)

            window.add_program("Program")
            program = window.programs[0]
            controls = window.program_controls[program["id"]]
            controls["Math"].setText("Draft math")
            self.assertEqual(window.save_status_label.text(), "Unsaved gage entry")
            with patch("program_management.QMessageBox.warning") as warning:
                QTest.mouseClick(controls["add_gage"], Qt.MouseButton.LeftButton)
            warning.assert_called_once()
            self.assertEqual(program_store.load()[0]["gages"], [])

            controls["Gage"].setText("GAGE-001")
            QTest.mouseClick(controls["add_gage"], Qt.MouseButton.LeftButton)

            saved_gage = program_store.load()[0]["gages"][0]
            self.assertEqual(saved_gage["info"]["Gage"], "GAGE-001")
            self.assertEqual(saved_gage["info"]["Math"], "Draft math")
            self.assertEqual(window.program_table.item(0, 4).text(), "GAGE-001")
            self.assertEqual(window.save_status_label.text(), "Saved")

    def test_type_and_supplier_fields_suggest_prior_saved_values(self):
        with tempfile.TemporaryDirectory() as directory:
            window = TaskListWindow(
                TaskStore(Path(directory) / "tasks.json"),
                program_store=ProgramStore(Path(directory) / "programs.json"),
            )
            self.addCleanup(window.close)
            window.add_program("Program")
            program_id = window.programs[0]["id"]
            controls = window.program_controls[program_id]
            controls["Gage"].setText("GAGE-001")
            controls["Type"].setText("Floor Console")
            controls["Supplier"].setText("Example Supplier")
            QTest.mouseClick(controls["add_gage"], Qt.MouseButton.LeftButton)
            window.new_gage(program_id)
            controls = window.program_controls[program_id]

            for field, prefix, expected in (
                ("Type", "floor", "Floor Console"),
                ("Supplier", "example", "Example Supplier"),
            ):
                completer = controls[field].completer()
                self.assertIsNotNone(completer)
                self.assertEqual(
                    completer.caseSensitivity(), Qt.CaseSensitivity.CaseInsensitive
                )
                completer.setCompletionPrefix(prefix)
                matches = completer.completionModel()
                self.assertEqual(matches.rowCount(), 1)
                self.assertEqual(matches.index(0, 0).data(), expected)

            self.assertIsNone(controls["Gage"].completer())

    def test_editing_saved_gage_updates_its_preview_cell_without_rebuilding_table(self):
        with tempfile.TemporaryDirectory() as directory:
            window = TaskListWindow(
                TaskStore(Path(directory) / "tasks.json"),
                program_store=ProgramStore(Path(directory) / "programs.json"),
            )
            self.addCleanup(window.close)
            window.add_program("Program")
            program_id = window.programs[0]["id"]
            controls = window.program_controls[program_id]
            controls["Gage"].setText("GAGE-001")
            controls["Math"].setText("Initial math")
            QTest.mouseClick(controls["add_gage"], Qt.MouseButton.LeftButton)
            controls = window.program_controls[program_id]
            math_cell = window.program_table.item(0, 2)

            with patch.object(
                window, "_render_program_table", wraps=window._render_program_table
            ) as render_table:
                controls["Math"].setText("Updated math")

            render_table.assert_not_called()
            self.assertIs(window.program_table.item(0, 2), math_cell)
            self.assertEqual(math_cell.text(), "Updated math")

    def test_new_gage_stays_a_draft_until_add_gage_is_clicked(self):
        with tempfile.TemporaryDirectory() as directory:
            store = TaskStore(Path(directory) / "tasks.json")
            program_store = ProgramStore(Path(directory) / "programs.json")
            window = TaskListWindow(store, program_store=program_store)
            self.addCleanup(window.close)

            window.add_program("Program name")
            program = window.programs[0]
            program_id = program["id"]
            controls = window.program_controls[program_id]
            controls["Gage"].setText("GAGE-001")
            controls["Math"].setText("Existing math")
            controls["milestone:RFQ"].click()
            QTest.mouseClick(controls["add_gage"], Qt.MouseButton.LeftButton)
            original_gage = program_store.load()[0]["gages"][0]

            new_gage_button = next(
                button
                for button in window.findChildren(QPushButton)
                if button.text() == "New Gage"
            )
            QTest.mouseClick(new_gage_button, Qt.MouseButton.LeftButton)

            current_program = program_store.load()[0]
            controls = window.program_controls[program_id]
            self.assertEqual(current_program["name"], "Program name")
            self.assertEqual(current_program["selected_gage_id"], original_gage["id"])
            self.assertEqual(len(current_program["gages"]), 1)
            self.assertEqual(window.program_drafts[program_id]["info"]["Gage"], "")
            self.assertEqual(window.program_drafts[program_id]["milestones"]["RFQ"], "")
            self.assertEqual(controls["name"].text(), "Program name")
            self.assertEqual(controls["Math"].text(), "")
            self.assertEqual(controls["notes"].toPlainText(), "")
            self.assertFalse(controls["milestone:RFQ"].isChecked())
            self.assertEqual(window.program_table.rowCount(), 1)
            self.assertEqual(window.program_table.item(0, 0).text(), "Program name")

    def test_new_gage_confirms_before_discarding_an_unsaved_draft(self):
        with tempfile.TemporaryDirectory() as directory:
            window = TaskListWindow(
                TaskStore(Path(directory) / "tasks.json"),
                program_store=ProgramStore(Path(directory) / "programs.json"),
            )
            self.addCleanup(window.close)
            window.add_program("Program")
            program_id = window.programs[0]["id"]
            controls = window.program_controls[program_id]
            controls["Gage"].setText("Draft gage")
            controls["Math"].setText("Draft math")

            with patch(
                "program_management.QMessageBox.question",
                return_value=QMessageBox.StandardButton.No,
            ):
                window.new_gage(program_id)
            self.assertEqual(
                window.program_drafts[program_id]["info"]["Gage"], "Draft gage"
            )
            self.assertEqual(
                window.program_drafts[program_id]["info"]["Math"], "Draft math"
            )

            with patch(
                "program_management.QMessageBox.question",
                return_value=QMessageBox.StandardButton.Yes,
            ):
                window.new_gage(program_id)
            self.assertTrue(
                all(not value for value in window.program_drafts[program_id]["info"].values())
            )
            self.assertEqual(
                window.program_controls[program_id]["Math"].text(), ""
            )

    def test_delete_selected_gage_requires_confirmation_and_removes_its_row(self):
        with tempfile.TemporaryDirectory() as directory:
            store = TaskStore(Path(directory) / "tasks.json")
            program_store = ProgramStore(Path(directory) / "programs.json")
            window = TaskListWindow(store, program_store=program_store)
            self.addCleanup(window.close)

            window.add_program("Program")
            program_id = window.programs[0]["id"]
            controls = window.program_controls[program_id]
            controls["Gage"].setText("GAGE-Z")
            QTest.mouseClick(controls["add_gage"], Qt.MouseButton.LeftButton)
            window.new_gage(program_id)
            controls = window.program_controls[program_id]
            controls["Gage"].setText("GAGE-A")
            QTest.mouseClick(controls["add_gage"], Qt.MouseButton.LeftButton)

            window.program_table.sortItems(4, Qt.SortOrder.AscendingOrder)
            self.assertEqual(window.program_table.item(0, 4).text(), "GAGE-A")
            window.program_table.selectRow(0)
            with patch(
                "program_management.QMessageBox.question",
                return_value=QMessageBox.StandardButton.No,
            ) as confirm:
                QTest.mouseClick(
                    window.delete_gage_button, Qt.MouseButton.LeftButton
                )
            confirm.assert_called_once()
            self.assertEqual(window.program_table.rowCount(), 2)

            window.program_table.selectRow(0)
            with patch(
                "program_management.QMessageBox.question",
                return_value=QMessageBox.StandardButton.Yes,
            ):
                QTest.mouseClick(
                    window.delete_gage_button, Qt.MouseButton.LeftButton
                )

            saved_program = program_store.load()[0]
            self.assertEqual(len(saved_program["gages"]), 1)
            self.assertEqual(saved_program["gages"][0]["info"]["Gage"], "GAGE-Z")
            self.assertEqual(window.program_table.rowCount(), 1)
            self.assertEqual(window.program_table.item(0, 4).text(), "GAGE-Z")

    def test_deleted_gage_can_be_undone_for_ten_seconds(self):
        with tempfile.TemporaryDirectory() as directory:
            store = TaskStore(Path(directory) / "tasks.json")
            program_store = ProgramStore(Path(directory) / "programs.json")
            window = TaskListWindow(store, program_store=program_store)
            self.addCleanup(window.close)

            window.add_program("Program")
            program_id = window.programs[0]["id"]
            controls = window.program_controls[program_id]
            controls["Gage"].setText("GAGE-UNDO")
            controls["Math"].setText("Saved math")
            QTest.mouseClick(controls["add_gage"], Qt.MouseButton.LeftButton)
            original_program = program_store.load()[0]

            window.program_table.selectRow(0)
            with patch(
                "program_management.QMessageBox.question",
                return_value=QMessageBox.StandardButton.Yes,
            ):
                QTest.mouseClick(
                    window.delete_gage_button, Qt.MouseButton.LeftButton
                )

            self.assertEqual(program_store.load()[0]["gages"], [])
            self.assertTrue(window.undo_gage_button.isEnabled())
            QTest.mouseClick(window.undo_gage_button, Qt.MouseButton.LeftButton)
            self.assertEqual(program_store.load()[0], original_program)
            self.assertFalse(window.undo_gage_button.isEnabled())
            self.assertEqual(window.program_table.item(0, 4).text(), "GAGE-UNDO")

            window._expire_gage_undo(window._gage_undo_generation)
            self.assertFalse(window.undo_gage_button.isEnabled())
            window.program_table.selectRow(0)
            with patch(
                "program_management.QMessageBox.question",
                return_value=QMessageBox.StandardButton.Yes,
            ):
                QTest.mouseClick(
                    window.delete_gage_button, Qt.MouseButton.LeftButton
                )
            window._expire_gage_undo(window._gage_undo_generation)
            self.assertFalse(window.undo_gage_button.isEnabled())
            self.assertEqual(program_store.load()[0]["gages"], [])

    def test_undo_gage_delete_refuses_to_restore_duplicate_gage_name(self):
        with tempfile.TemporaryDirectory() as directory:
            program_store = ProgramStore(Path(directory) / "programs.json")
            window = TaskListWindow(
                TaskStore(Path(directory) / "tasks.json"),
                program_store=program_store,
            )
            self.addCleanup(window.close)
            window.add_program("Program")
            program_id = window.programs[0]["id"]
            controls = window.program_controls[program_id]
            controls["Gage"].setText("GAGE-001")
            QTest.mouseClick(controls["add_gage"], Qt.MouseButton.LeftButton)

            window.program_table.selectRow(0)
            with patch(
                "program_management.QMessageBox.question",
                return_value=QMessageBox.StandardButton.Yes,
            ):
                QTest.mouseClick(
                    window.delete_gage_button, Qt.MouseButton.LeftButton
                )

            window.new_gage(program_id)
            window.program_controls[program_id]["Gage"].setText("GAGE-001")
            QTest.mouseClick(
                window.program_controls[program_id]["add_gage"],
                Qt.MouseButton.LeftButton,
            )
            with patch("program_management.QMessageBox.warning") as warning:
                QTest.mouseClick(window.undo_gage_button, Qt.MouseButton.LeftButton)

            warning.assert_called_once()
            self.assertEqual(len(program_store.load()[0]["gages"]), 1)
            self.assertTrue(window.undo_gage_button.isEnabled())


if __name__ == "__main__":
    unittest.main()

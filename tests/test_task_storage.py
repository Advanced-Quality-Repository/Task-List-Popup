"""Persistence and migration tests for task_storage.py.

unittest discovery calls these tests to validate TaskStore, ProgramStore, and
the public task parser re-exported by task_list.py.
"""

import json
import tempfile
import unittest
from pathlib import Path

from task_storage import ProgramStore, TaskStore
from task_list import parse_tasks


class TaskStoreTests(unittest.TestCase):
    def test_parse_tasks_accepts_bullets_and_numbered_lines(self):
        self.assertEqual(
            parse_tasks(" - First task\n2. Second task\n\nPlain task "),
            ["First task", "Second task", "Plain task"],
        )

    def test_round_trip_tasks(self):
        with tempfile.TemporaryDirectory() as directory:
            store = TaskStore(Path(directory) / "nested" / "tasks.json")
            tasks = [
                {
                    "id": "abc123",
                    "text": "Finish notes",
                    "completed": True,
                    "notes": "Check the latest file.",
                    "notes_updated_at": "2026-11-23",
                    "completion_note": "Sent the updated notes.",
                    "completed_at": "2026-11-24",
                    "created_at": "2026-11-20",
                    "due_date": "2026-12-10",
                    "priority": "High",
                },
                {
                    "id": "def456",
                    "text": "Café follow-up",
                    "completed": False,
                    "notes": "",
                    "notes_updated_at": "",
                    "completion_note": "",
                    "completed_at": "",
                    "created_at": "",
                    "due_date": "",
                    "priority": "Normal",
                },
            ]

            store.save(tasks)

            self.assertEqual(store.load(), tasks)

    def test_existing_tasks_default_notes_and_closure_fields(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "tasks.json"
            path.write_text(
                json.dumps(
                    [{"id": "abc123", "text": "Existing task", "completed": False}]
                ),
                encoding="utf-8",
            )
            store = TaskStore(path)

            self.assertEqual(
                store.load(),
                [
                    {
                        "id": "abc123",
                        "text": "Existing task",
                        "completed": False,
                        "notes": "",
                        "notes_updated_at": "",
                        "completion_note": "",
                        "completed_at": "",
                        "created_at": "",
                        "due_date": "",
                        "priority": "Normal",
                    }
                ],
            )

    def test_missing_file_is_an_empty_list(self):
        with tempfile.TemporaryDirectory() as directory:
            store = TaskStore(Path(directory) / "tasks.json")

            self.assertEqual(store.load(), [])

    def test_invalid_json_is_reported_without_replacing_the_file(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "tasks.json"
            path.write_text("{", encoding="utf-8")
            store = TaskStore(path)

            with self.assertRaises(ValueError):
                store.load()

            self.assertEqual(path.read_text(encoding="utf-8"), "{")

    def test_invalid_task_shape_is_reported(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "tasks.json"
            path.write_text(json.dumps([{"text": "No id"}]), encoding="utf-8")
            store = TaskStore(path)

            with self.assertRaises(ValueError):
                store.load()

    def test_invalid_due_date_or_priority_is_reported(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "tasks.json"
            base_task = {
                "id": "abc123",
                "text": "Task",
                "completed": False,
                "due_date": "not-a-date",
                "priority": "Normal",
            }
            path.write_text(json.dumps([base_task]), encoding="utf-8")
            with self.assertRaises(ValueError):
                TaskStore(path).load()

            base_task["due_date"] = ""
            base_task["priority"] = "Urgent"
            path.write_text(json.dumps([base_task]), encoding="utf-8")
            with self.assertRaises(ValueError):
                TaskStore(path).load()

    def test_existing_note_update_date_defaults_and_invalid_date_is_rejected(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "tasks.json"
            task = {
                "id": "abc123",
                "text": "Task",
                "completed": False,
                "notes": "Existing note",
            }
            path.write_text(json.dumps([task]), encoding="utf-8")
            self.assertEqual(TaskStore(path).load()[0]["notes_updated_at"], "")

            task["notes_updated_at"] = "not-a-date"
            path.write_text(json.dumps([task]), encoding="utf-8")
            with self.assertRaises(ValueError):
                TaskStore(path).load()

    def test_program_store_migrates_component_to_math(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "programs.json"
            path.write_text(
                json.dumps(
                    [
                        {
                            "id": "program-1",
                            "name": "Example",
                            "info": {
                                "Type": "FC",
                                "Component": "MCM",
                            },
                            "milestones": {},
                        }
                    ]
                ),
                encoding="utf-8",
            )

            program = ProgramStore(path).load()[0]

            self.assertEqual(program["gages"][0]["info"]["Math"], "MCM")
            self.assertEqual(program["gages"][0]["info"]["GD&T#"], "")
            self.assertNotIn("Component", program["gages"][0]["info"])
            self.assertEqual(program["selected_gage_id"], program["gages"][0]["id"])


if __name__ == "__main__":
    unittest.main()

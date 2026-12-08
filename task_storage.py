"""Typed task/program records and atomic JSON persistence.

task_list.py and task_window.py construct TaskStore and ProgramStore;
task_workflows.py and program_management.py use them to load and save user
data. excel_export.py reads the Program schema when creating spreadsheet rows;
storage does not depend on UI modules.
"""

import json
import os
from datetime import date
from pathlib import Path
from typing import TypedDict


PROGRAM_INFO_FIELDS = (
    "Type",
    "Math",
    "GD&T#",
    "Gage",
    "Homeline",
    "Supplier",
    "Gage#",
    "TID#",
)
HOMELINE_VALUES = ("ADR", "ALZ", "BLF", "IMO1", "IMO3")
PROGRAM_MILESTONES = (
    "RFQ",
    "Concept",
    "Design",
    "Build",
    "Gage R",
    "Tag Applied",
    "OWI",
    "Math to Met",
    "CMM Program",
    "Shipped",
    "Gage R&R",
    "SLA Ordered",
)
PROGRAM_TABLE_FIELDS = (
    ("Program", "name"),
    ("Type", "Type"),
    ("Math", "Math"),
    ("GD&T#", "GD&T#"),
    ("Gage", "Gage"),
    ("Homeline", "Homeline"),
    ("Supplier", "Supplier"),
    ("Gage#", "Gage#"),
    ("TID", "TID#"),
)
TASK_PRIORITIES = ("Low", "Normal", "High")


class Task(TypedDict):
    id: str
    text: str
    completed: bool
    notes: str
    notes_updated_at: str
    completion_note: str
    completed_at: str
    created_at: str
    due_date: str
    priority: str


class ProgramGage(TypedDict):
    id: str
    info: dict[str, str]
    milestones: dict[str, str]
    notes: str


class Program(TypedDict):
    id: str
    name: str
    gages: list[ProgramGage]
    selected_gage_id: str


class TaskStore:
    def __init__(self, path: Path) -> None:
        self.path = path

    def load(self) -> list[Task]:
        if not self.path.exists():
            return []
        try:
            contents = json.loads(self.path.read_text(encoding="utf-8"))
        except json.JSONDecodeError as error:
            raise ValueError(f"Task file is not valid JSON: {self.path}") from error
        if not isinstance(contents, list):
            raise ValueError(f"Task file must contain a list: {self.path}")

        tasks = []
        for task in contents:
            if (
                not isinstance(task, dict)
                or not isinstance(task.get("id"), str)
                or not isinstance(task.get("text"), str)
                or not isinstance(task.get("completed"), bool)
                or not isinstance(task.get("notes", ""), str)
                or not isinstance(task.get("notes_updated_at", ""), str)
                or not isinstance(task.get("completion_note", ""), str)
                or not isinstance(task.get("completed_at", ""), str)
                or not isinstance(task.get("created_at", ""), str)
                or not isinstance(task.get("due_date", ""), str)
                or not isinstance(task.get("priority", "Normal"), str)
            ):
                raise ValueError(f"Task file contains an invalid task: {self.path}")
            due_date = task.get("due_date", "")
            notes_updated_at = task.get("notes_updated_at", "")
            priority = task.get("priority", "Normal")
            if due_date:
                try:
                    if date.fromisoformat(due_date).isoformat() != due_date:
                        raise ValueError
                except ValueError as error:
                    raise ValueError(
                        f"Task file contains an invalid due date: {self.path}"
                    ) from error
            if notes_updated_at:
                try:
                    if date.fromisoformat(notes_updated_at).isoformat() != notes_updated_at:
                        raise ValueError
                except ValueError as error:
                    raise ValueError(
                        f"Task file contains an invalid notes update date: {self.path}"
                    ) from error
            if priority not in TASK_PRIORITIES:
                raise ValueError(f"Task file contains an invalid task: {self.path}")
            tasks.append(
                {
                    "id": task["id"],
                    "text": task["text"],
                    "completed": task["completed"],
                    "notes": task.get("notes", ""),
                    "notes_updated_at": notes_updated_at,
                    "completion_note": task.get("completion_note", ""),
                    "completed_at": task.get("completed_at", ""),
                    "created_at": task.get("created_at", ""),
                    "due_date": due_date,
                    "priority": priority,
                }
            )
        return tasks

    def save(self, tasks: list[Task]) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        temporary_path = self.path.with_suffix(self.path.suffix + ".tmp")
        try:
            temporary_path.write_text(
                json.dumps(tasks, ensure_ascii=False, indent=2) + "\n",
                encoding="utf-8",
            )
            os.replace(temporary_path, self.path)
        except OSError:
            temporary_path.unlink(missing_ok=True)
            raise


class ProgramStore:
    def __init__(self, path: Path) -> None:
        self.path = path

    def load(self) -> list[Program]:
        if not self.path.exists():
            return []
        try:
            contents = json.loads(self.path.read_text(encoding="utf-8"))
        except json.JSONDecodeError as error:
            raise ValueError(f"Program file is not valid JSON: {self.path}") from error
        if not isinstance(contents, list):
            raise ValueError(f"Program file must contain a list: {self.path}")

        programs: list[Program] = []
        for program in contents:
            if (
                not isinstance(program, dict)
                or not isinstance(program.get("id"), str)
                or not isinstance(program.get("name"), str)
            ):
                raise ValueError(f"Program file contains an invalid program: {self.path}")

            if "gages" in program:
                raw_gages = program["gages"]
                if not isinstance(raw_gages, list):
                    raise ValueError(
                        f"Program file contains an invalid program: {self.path}"
                    )
                gages = [
                    self._load_gage(gage) for gage in raw_gages
                ]
                selected_gage_id = program.get("selected_gage_id", "")
                if not isinstance(selected_gage_id, str):
                    raise ValueError(
                        f"Program file contains an invalid program: {self.path}"
                    )
                if selected_gage_id not in {gage["id"] for gage in gages}:
                    selected_gage_id = gages[0]["id"] if gages else ""
            else:
                legacy_info = program.get("info")
                legacy_milestones = program.get("milestones")
                if not isinstance(legacy_info, dict) or not isinstance(
                    legacy_milestones, dict
                ):
                    raise ValueError(
                        f"Program file contains an invalid program: {self.path}"
                    )
                gage_id = f"{program['id']}-gage-1"
                gages = [
                    self._load_gage(
                        {
                            "id": gage_id,
                            "info": legacy_info,
                            "milestones": legacy_milestones,
                        }
                    )
                ]
                selected_gage_id = gage_id

            programs.append(
                {
                    "id": program["id"],
                    "name": program["name"],
                    "gages": gages,
                    "selected_gage_id": selected_gage_id,
                }
            )
        return programs

    def _load_gage(self, gage: object) -> ProgramGage:
        if (
            not isinstance(gage, dict)
            or not isinstance(gage.get("id"), str)
            or not isinstance(gage.get("info"), dict)
            or not isinstance(gage.get("milestones"), dict)
        ):
            raise ValueError(f"Program file contains an invalid gage: {self.path}")
        legacy_component = gage["info"].get("Component", "")
        if not isinstance(legacy_component, str):
            raise ValueError(f"Program file contains an invalid gage: {self.path}")

        info = {}
        for field in PROGRAM_INFO_FIELDS:
            value = gage["info"].get(
                field, legacy_component if field == "Math" else ""
            )
            if not isinstance(value, str):
                raise ValueError(f"Program file contains an invalid gage: {self.path}")
            info[field] = value
        milestones = {}
        for milestone in PROGRAM_MILESTONES:
            value = gage["milestones"].get(milestone, "")
            if not isinstance(value, str):
                raise ValueError(f"Program file contains an invalid gage: {self.path}")
            milestones[milestone] = value
        notes = gage.get("notes", "")
        if not isinstance(notes, str):
            raise ValueError(f"Program file contains an invalid gage: {self.path}")
        return {
            "id": gage["id"],
            "info": info,
            "milestones": milestones,
            "notes": notes,
        }

    def save(self, programs: list[Program]) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        temporary_path = self.path.with_suffix(self.path.suffix + ".tmp")
        try:
            temporary_path.write_text(
                json.dumps(programs, ensure_ascii=False, indent=2) + "\n",
                encoding="utf-8",
            )
            os.replace(temporary_path, self.path)
        except OSError:
            temporary_path.unlink(missing_ok=True)
            raise

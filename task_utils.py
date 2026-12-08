"""Task input parsing and single-instance helpers.

task_workflows.py calls parse_tasks when adding pasted task lines; task_list.py
calls acquire_instance_lock before loading storage and opening the window.
"""

import re
from pathlib import Path

from PyQt6.QtCore import QLockFile


def parse_tasks(text: str) -> list[str]:
    """Split pasted lines into task names and remove common bullet markers."""
    tasks = []
    for line in text.splitlines():
        task = re.sub(r"^\s*(?:[-*•]\s+|\d+[.)]\s+)", "", line).strip()
        if task:
            tasks.append(task)
    return tasks

def acquire_instance_lock(path: Path) -> QLockFile | None:
    path.parent.mkdir(parents=True, exist_ok=True)
    lock = QLockFile(str(path))
    if lock.tryLock(0):
        return lock
    if lock.error() == QLockFile.LockError.LockFailedError:
        return None
    raise OSError(f"Could not create application lock file: {path}")

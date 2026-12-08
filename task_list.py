"""Application entry point for Task List Popup.

Windows shortcuts and the unlock-task trigger call main() here. It creates the
Qt application, loads JSON stores, acquires the single-instance lock, and
delegates the UI to task_window.py. Dialogs and utility functions are
re-exported for existing callers.
"""

import sys
from pathlib import Path

from PyQt6.QtCore import QStandardPaths
from PyQt6.QtGui import QIcon
from PyQt6.QtWidgets import QApplication, QMessageBox

from task_dialogs import CompletionNoteDialog, TaskEditorDialog
from task_storage import ProgramStore, TaskStore
from task_utils import acquire_instance_lock, parse_tasks
from task_window import TaskListWindow


def _app_resource_path(name: str) -> Path:
    bundle_dir = getattr(sys, "_MEIPASS", Path(__file__).resolve().parent)
    return Path(bundle_dir) / name


def main() -> int:
    app = QApplication(sys.argv)
    app.setApplicationName("Task List Popup")
    app.setOrganizationName("Personal Tools")
    app.setStyle("Fusion")
    app_icon = QIcon(str(_app_resource_path("TaskListPopup.ico")))
    if not app_icon.isNull():
        app.setWindowIcon(app_icon)

    data_dir = Path(
        QStandardPaths.writableLocation(
            QStandardPaths.StandardLocation.AppDataLocation
        )
    )
    try:
        instance_lock = acquire_instance_lock(data_dir / "task_list.lock")
        if instance_lock is None:
            return 0
        store = TaskStore(data_dir / "tasks.json")
        window = TaskListWindow(store, popup="--unlock" in sys.argv[1:])
        if not app_icon.isNull():
            window.setWindowIcon(app_icon)
    except (OSError, ValueError) as error:
        QMessageBox.critical(None, "Could not load tasks", str(error))
        return 1

    window.show()
    if window.popup:
        window.raise_()
        window.activateWindow()
    try:
        return app.exec()
    finally:
        instance_lock.unlock()


if __name__ == "__main__":
    raise SystemExit(main())

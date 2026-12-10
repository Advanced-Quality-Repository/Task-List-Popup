# Task List Popup

A small PyQt6 checklist for Windows. Add one task per line, paste lines starting
with bullets, and switch between current and historical tasks. When you complete
a task, you can add a closing note; the app records the closing date. The
creation date is shown beside each task. Search Current and History independently.
Edit a task to set an optional due date and Low, Normal, or High priority;
you can also change priority directly from the task card. Overdue dates are
highlighted. Sort Current and History independently by priority or creation
date; the default order is unchanged, and tasks without a creation date stay at
the end of date-sorted lists. Current tasks show an "Update needed" reminder
after three days without a note update; adding or changing notes resets the
reminder. A save-status indicator reports successful saves.
The checklist is saved in your Windows AppData folder. The Programs tab lets
you add program records, edit their details, select a Homeline, and record
milestone dates in a spreadsheet preview.
The Math and GD&T# fields are included in each program, and milestone date cells
in the preview are editable in `YYYY-MM-DD` format. Each program can contain
multiple gages. Use New Gage to start a blank, unsaved entry; fill its fields
and click Add Gage to save it to the preview. Select a saved gage to edit its
details. The preview lists every saved gage in the selected program; click a
column header to sort by that column. Click the **F** toggle in a column header
to freeze that column and every column to its left while scrolling horizontally.
Click a frozen column's toggle to unfreeze it and all columns to its right.
Search across all programs by program, type, supplier, gage name, or gage number.
Each gage also has a persistent Notes area beside its details. Type and Supplier
fields suggest matching values
from previously saved gages. Select a preview row and use Delete Selected Gage
to remove it after confirmation; Undo Delete is available for 10 seconds. Use
Write to Excel to replace the contents of the `Gage Summary` worksheet in the
active open workbook with all saved programs, gages, milestone dates, and notes.
The app verifies the written data and selects the target worksheet; the workbook
remains open and unsaved for you to review and save.

## Modules

- `task_list.py` is the entry point used by the app shortcut and Windows unlock
  trigger. It initializes Qt, acquires the single-instance lock, loads the
  stores, and constructs the main window.
- `task_window.py` owns the top-level window and builds task-page controls. It
  composes `task_workflows.py` and `program_management.py` for feature behavior.
- `task_workflows.py` renders and sorts task cards and handles task actions.
  Task-page signals and task-card buttons in `task_window.py` call these
  methods; changes are saved through `task_storage.py`.
- `program_management.py` builds and handles the Programs tab. Its UI signals
  call its gage/program handlers, which persist through `task_storage.py` and
  call `excel_export.py` when the user requests Excel output.
- `task_dialogs.py` contains dialogs instantiated by `task_workflows.py`.
- `task_utils.py` parses pasted tasks for `task_workflows.py` and supplies the
  single-instance lock helper used by `task_list.py`.
- `task_storage.py` defines task/program data shapes and JSON persistence. The
  UI and Excel modules depend on it; it does not depend on UI code.
- `excel_export.py` converts stored program data to rows and automates an open
  Excel workbook when called from `program_management.py`.
- `tests/` contains regression tests for these modules and runs with
  `python -m unittest discover -s tests`.

The current release number is in `VERSION`; `build_installer.ps1` uses it for
the installer, and `CHANGELOG.md` records changes by version and date.

See [CHANGELOG.md](./CHANGELOG.md) for dated release notes.
`TaskListPopup.ico` supplies the artwork used by the app window, executable,
installer, and shortcuts.

## Set up

### Install on another Windows PC

Run `dist\Task_List_Popup_Setup.exe`. The installer includes the app and its
Python, Qt, and Excel-integration runtime dependencies; the recipient does not
need Python or an internet connection. Excel must be installed to use
Write to Excel. The installer creates a Start menu shortcut and can create a
desktop shortcut.

The installer includes the corresponding application source in its `source`
folder and third-party license notices in `licenses`. The application is
distributed under GPL-3.0-only.

### Build the installer

On the Windows build PC, install Inno Setup 6 and run:

```powershell
winget install --id JRSoftware.InnoSetup -e
powershell -ExecutionPolicy Bypass -File .\build_installer.ps1
```

The build script installs the packaging dependencies into `.venv` and writes
the installer to `dist\Task_List_Popup_Setup.exe`. Only the build PC needs
Python and Inno Setup.

To show the list automatically after each Windows unlock, run this from the
installed app's folder:

```powershell
powershell -ExecutionPolicy Bypass -File .\install_unlock_task.ps1
```

### Run from source

From the `Task_List_Popup` folder, run:

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe .\task_list.py
```

To show the list automatically after each Windows unlock, install its
per-user Task Scheduler trigger:

```powershell
powershell -ExecutionPolicy Bypass -File .\install_unlock_task.ps1
```

The app allows only one running instance, so an unlock trigger will not open a
second window if the task list is already open. The script registers a task for
the current Windows user; it does not require administrator access. To remove
the trigger later, run:

```powershell
Unregister-ScheduledTask -TaskName "Task List Popup" -Confirm:$false
```

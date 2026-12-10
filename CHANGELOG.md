# Change Log

Versions use `MAJOR.MINOR.PATCH`; dates use ISO format (`YYYY-MM-DD`).

## 1.0.7 - 2026-12-10

- Add per-column freeze toggles to the Programs preview; freezing a column also
  keeps every column to its left visible.
- Keep frozen preview columns visible and sized after the scrolling table hides
  them.

## 1.0.6 - 2026-12-10

- Verify Excel confirms the exported gage data and identify the target workbook.
- Keep Program and Type columns fixed while horizontally scrolling the preview.

## 1.0.5 - 2026-12-08

- Add a three-day status-update reminder to current tasks without reordering
  the manually prioritized list.

## 1.0.4 - 2026-12-07

- Point Windows shortcuts directly at the installed icon asset to avoid stale
  executable-icon cache entries.

## 1.0.3 - 2026-12-07

- Applied the supplied artwork to the app window, executable, installer, and
  Start menu/Desktop shortcuts.

## 1.0.2 - 2026-12-07

- Split task rendering, sorting, persistence, and task actions into
  `task_workflows.py`, leaving `task_window.py` focused on window and page
  construction.

## 1.0.1 - 2026-12-07

- Split the application launcher, task window, program/gage workflows, dialogs,
  and task utilities into separate Python modules.
- Documented module responsibilities and runtime call relationships.
- Added this date- and version-based change log.

## 1.0.0 - 2026-12-03

- Established the first packaged Windows installer release.

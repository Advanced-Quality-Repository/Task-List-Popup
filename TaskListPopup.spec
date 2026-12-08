"""PyInstaller build recipe invoked by build_installer.ps1.

PyInstaller executes this file to bundle the task_list.py entry point and
statically discover the application's imported modules and runtime libraries.
"""

from PyInstaller.utils.hooks import collect_submodules

hiddenimports = [
    "pythoncom",
    "pywintypes",
    "win32com.client",
    *collect_submodules("win32com.client"),
]

a = Analysis(
    ["task_list.py"],
    pathex=[],
    binaries=[],
    datas=[("TaskListPopup.ico", ".")],
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)
pyz = PYZ(a.pure)
exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="TaskListPopup",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    icon="TaskListPopup.ico",
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    name="TaskListPopup",
)

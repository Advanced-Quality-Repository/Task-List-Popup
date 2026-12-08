$ErrorActionPreference = "Stop"

$projectPath = $PSScriptRoot
Set-Location $projectPath

$version = (Get-Content (Join-Path $projectPath "VERSION") -Raw).Trim()
if ($version -notmatch '^\d+\.\d+\.\d+$') {
    throw "VERSION must contain a semantic version such as 1.0.1."
}

$python = Join-Path $projectPath ".venv\Scripts\python.exe"
if (-not (Test-Path $python)) {
    throw "Create the project virtual environment first: py -3 -m venv .venv"
}

$isccCommand = Get-Command ISCC.exe -ErrorAction SilentlyContinue
if ($isccCommand) {
    $iscc = $isccCommand.Source
} else {
    $isccCandidates = @(
        (Join-Path ${env:ProgramFiles(x86)} "Inno Setup 6\ISCC.exe"),
        (Join-Path $env:ProgramFiles "Inno Setup 6\ISCC.exe"),
        (Join-Path $env:LOCALAPPDATA "Programs\Inno Setup 6\ISCC.exe")
    )
    $iscc = $isccCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
}
if (-not $iscc) {
    throw "Inno Setup 6 is required on the build PC. Install it with: winget install --id JRSoftware.InnoSetup -e"
}

& $python -m pip install -r requirements.txt -r requirements-build.txt
if ($LASTEXITCODE -ne 0) {
    throw "Could not install the application and packaging dependencies."
}

& $python -m PyInstaller --noconfirm --clean --distpath dist --workpath build TaskListPopup.spec
if ($LASTEXITCODE -ne 0) {
    throw "PyInstaller failed to build the application."
}

$appOutput = Join-Path $projectPath "dist\TaskListPopup"
$sourceOutput = Join-Path $appOutput "source"
$licensesOutput = Join-Path $appOutput "licenses"
New-Item -ItemType Directory -Force -Path $sourceOutput, $licensesOutput | Out-Null

$sourceFiles = @(
    "task_list.py",
    "task_window.py",
    "task_workflows.py",
    "program_management.py",
    "task_dialogs.py",
    "task_utils.py",
    "TaskListPopup.ico",
    "task_storage.py",
    "excel_export.py",
    "README.md",
    "CHANGELOG.md",
    "VERSION",
    "requirements.txt",
    "requirements-build.txt",
    "LICENSE",
    "TaskListPopup.spec",
    "TaskListPopup.iss",
    "build_installer.ps1",
    "install_unlock_task.ps1"
)
foreach ($file in $sourceFiles) {
    Copy-Item (Join-Path $projectPath $file) $sourceOutput
}
$sourceTests = Join-Path $sourceOutput "tests"
if (Test-Path $sourceTests) {
    Remove-Item -LiteralPath $sourceTests -Recurse -Force
}
New-Item -ItemType Directory -Force -Path $sourceTests | Out-Null
Get-ChildItem (Join-Path $projectPath "tests") -File -Filter "*.py" |
    Copy-Item -Destination $sourceTests

$sitePackages = Join-Path $projectPath ".venv\Lib\site-packages"
$pyqtLicense = Get-ChildItem $sitePackages -Directory -Filter "pyqt6-*.dist-info" |
    ForEach-Object { Join-Path $_.FullName "licenses\LICENSE" } |
    Where-Object { Test-Path $_ } |
    Select-Object -First 1
if (-not $pyqtLicense) {
    throw "Could not locate the PyQt6 GPL license text."
}
Copy-Item $pyqtLicense (Join-Path $licensesOutput "PyQt6-GPL-3.0.txt")

$pyqtSipLicense = Get-ChildItem $sitePackages -Directory -Filter "pyqt6_sip-*.dist-info" |
    ForEach-Object { Join-Path $_.FullName "licenses\LICENSE" } |
    Where-Object { Test-Path $_ } |
    Select-Object -First 1
if ($pyqtSipLicense) {
    Copy-Item $pyqtSipLicense (Join-Path $licensesOutput "PyQt6-SIP-license.txt")
}

$qtLicense = Get-ChildItem $sitePackages -Directory -Filter "pyqt6_qt6-*.dist-info" |
    ForEach-Object { Join-Path $_.FullName "LICENSE" } |
    Where-Object { Test-Path $_ } |
    Select-Object -First 1
if ($qtLicense) {
    Copy-Item $qtLicense (Join-Path $licensesOutput "Qt-LGPL-3.0.txt")
}

$pywin32Licenses = Get-ChildItem $sitePackages -Directory -Filter "pywin32-*.dist-info" |
    ForEach-Object { Join-Path $_.FullName "licenses" } |
    Where-Object { Test-Path $_ } |
    Select-Object -First 1
if ($pywin32Licenses) {
    Copy-Item $pywin32Licenses (Join-Path $licensesOutput "pywin32") -Recurse -Force
}

$pyinstallerLicense = Get-ChildItem $sitePackages -Directory -Filter "pyinstaller-*.dist-info" |
    ForEach-Object { Join-Path $_.FullName "licenses\COPYING.txt" } |
    Where-Object { Test-Path $_ } |
    Select-Object -First 1
if ($pyinstallerLicense) {
    Copy-Item $pyinstallerLicense (Join-Path $licensesOutput "PyInstaller-COPYING.txt")
}

$pythonHome = & $python -c "import sys; print(sys.base_prefix)"
$pythonLicense = Join-Path $pythonHome "LICENSE.txt"
if (Test-Path $pythonLicense) {
    Copy-Item $pythonLicense (Join-Path $licensesOutput "Python-LICENSE.txt")
}

$installerScript = Join-Path $projectPath "TaskListPopup.iss"
$env:TASK_LIST_APP_VERSION = $version
& $iscc $installerScript
if ($LASTEXITCODE -ne 0) {
    throw "Inno Setup failed to create the installer."
}

Write-Host "Installer created: $(Join-Path $projectPath 'dist\Task_List_Popup_Setup.exe')"

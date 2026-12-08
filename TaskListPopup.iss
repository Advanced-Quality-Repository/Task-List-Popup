#define AppName "Task List Popup"
#define AppVersion GetEnv("TASK_LIST_APP_VERSION")
#define AppExeName "TaskListPopup.exe"

[Setup]
AppId={{9357D375-BB7A-46B9-94F3-273524A3549B}
AppName={#AppName}
AppVersion={#AppVersion}
AppPublisher=Personal Tools
DefaultDirName={localappdata}\Programs\Task List Popup
DefaultGroupName={#AppName}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=dist
OutputBaseFilename=Task_List_Popup_Setup
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
SetupIconFile=TaskListPopup.ico
UninstallDisplayName={#AppName}

[Tasks]
Name: "desktopicon"; Description: "Create a desktop shortcut"; GroupDescription: "Additional shortcuts:"

[Files]
Source: "dist\TaskListPopup\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "install_unlock_task.ps1"; DestDir: "{app}"; Flags: ignoreversion
Source: "TaskListPopup.ico"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\{#AppName}"; Filename: "{app}\{#AppExeName}"; IconFilename: "{app}\TaskListPopup.ico"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExeName}"; IconFilename: "{app}\TaskListPopup.ico"; Tasks: desktopicon

[Run]
Filename: "{app}\{#AppExeName}"; Description: "Launch {#AppName}"; Flags: nowait postinstall skipifsilent

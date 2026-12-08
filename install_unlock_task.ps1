$ErrorActionPreference = "Stop"

$projectPath = $PSScriptRoot
$packagedApp = Join-Path $projectPath "TaskListPopup.exe"
$pythonw = Join-Path $projectPath ".venv\Scripts\pythonw.exe"
$python = Join-Path $projectPath ".venv\Scripts\python.exe"
$app = Join-Path $projectPath "task_list.py"
$taskName = "Task List Popup"

if (Test-Path $packagedApp) {
    $command = $packagedApp
    $arguments = "--unlock"
} else {
    if (-not (Test-Path $pythonw) -or -not (Test-Path $app)) {
        throw "The packaged app or project .venv is missing. Follow the setup steps in README.md first."
    }

    & $python -c "import PyQt6" 2>$null
    if ($LASTEXITCODE -ne 0) {
        throw "PyQt6 is not installed. Run .\.venv\Scripts\python.exe -m pip install -r requirements.txt"
    }
    $command = $pythonw
    $arguments = ('"{0}" --unlock' -f $app)
}

$identity = [System.Security.Principal.WindowsIdentity]::GetCurrent()
$userId = [System.Security.Principal.SecurityIdentifier]::new(
    $identity.User.Value
).Value
$commandXml = [System.Security.SecurityElement]::Escape($command)
$appXml = [System.Security.SecurityElement]::Escape($arguments)
$workingDirectoryXml = [System.Security.SecurityElement]::Escape($projectPath)

$taskXml = @"
<Task version="1.4" xmlns="http://schemas.microsoft.com/windows/2004/02/mit/task">
  <RegistrationInfo>
    <Description>Show the task list when this user unlocks Windows.</Description>
  </RegistrationInfo>
  <Triggers>
    <SessionStateChangeTrigger>
      <Enabled>true</Enabled>
      <StateChange>SessionUnlock</StateChange>
      <UserId>$userId</UserId>
    </SessionStateChangeTrigger>
  </Triggers>
  <Principals>
    <Principal id="Author">
      <UserId>$userId</UserId>
      <LogonType>InteractiveToken</LogonType>
      <RunLevel>LeastPrivilege</RunLevel>
    </Principal>
  </Principals>
  <Settings>
    <MultipleInstancesPolicy>IgnoreNew</MultipleInstancesPolicy>
    <DisallowStartIfOnBatteries>false</DisallowStartIfOnBatteries>
    <StopIfGoingOnBatteries>false</StopIfGoingOnBatteries>
    <ExecutionTimeLimit>PT0S</ExecutionTimeLimit>
    <Enabled>true</Enabled>
    <StartWhenAvailable>true</StartWhenAvailable>
  </Settings>
  <Actions Context="Author">
    <Exec>
      <Command>$commandXml</Command>
      <Arguments>$appXml</Arguments>
      <WorkingDirectory>$workingDirectoryXml</WorkingDirectory>
    </Exec>
  </Actions>
</Task>
"@

Register-ScheduledTask -TaskName $taskName -Xml $taskXml -Force | Out-Null
Write-Host "Installed '$taskName'. The list will appear when you unlock Windows."

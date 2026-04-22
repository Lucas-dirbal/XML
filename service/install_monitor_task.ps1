param(
    [string]$TaskName = "XML Monitor Web",
    [switch]$StartNow
)

$ErrorActionPreference = "Stop"

$currentUser = "{0}\{1}" -f $env:USERDOMAIN, $env:USERNAME
$launcherPath = Join-Path $PSScriptRoot "run_monitor_task.ps1"
$powershellExe = Join-Path $env:SystemRoot "System32\WindowsPowerShell\v1.0\powershell.exe"

if (-not (Test-Path -LiteralPath $launcherPath)) {
    throw "Launcher nao encontrado: $launcherPath"
}

$actionArgs = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$launcherPath`""
$action = New-ScheduledTaskAction -Execute $powershellExe -Argument $actionArgs
$trigger = New-ScheduledTaskTrigger -AtLogOn -User $currentUser
$settings = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -ExecutionTimeLimit (New-TimeSpan -Hours 0) `
    -MultipleInstances IgnoreNew `
    -RestartCount 3 `
    -RestartInterval (New-TimeSpan -Minutes 1) `
    -StartWhenAvailable
$principal = New-ScheduledTaskPrincipal -UserId $currentUser -LogonType Interactive -RunLevel Limited

Register-ScheduledTask `
    -TaskName $TaskName `
    -Action $action `
    -Trigger $trigger `
    -Settings $settings `
    -Principal $principal `
    -Force | Out-Null

Write-Host "Tarefa '$TaskName' registrada para iniciar no logon de $currentUser."
Write-Host "Launcher: $launcherPath"

if ($StartNow) {
    & $launcherPath
    Write-Host "O launcher foi executado agora."
}

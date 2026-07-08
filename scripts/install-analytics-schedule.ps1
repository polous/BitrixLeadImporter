$ErrorActionPreference = 'Stop'

$root = Resolve-Path (Join-Path $PSScriptRoot '..')
$runScript = Join-Path $root 'scripts\run-analytics.ps1'
$taskName = 'Bitrix Lead Importer Analytics'

if (-not (Test-Path $runScript)) {
    throw "Run script not found: $runScript"
}

$action = New-ScheduledTaskAction `
    -Execute 'powershell.exe' `
    -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$runScript`"" `
    -WorkingDirectory $root

$trigger = New-ScheduledTaskTrigger -Daily -At '18:00'
$settings = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -StartWhenAvailable `
    -ExecutionTimeLimit (New-TimeSpan -Hours 2)

Register-ScheduledTask `
    -TaskName $taskName `
    -Action $action `
    -Trigger $trigger `
    -Settings $settings `
    -Description 'Builds Bitrix Lead Importer analytics and publishes it to Google Sheets.' `
    -Force | Out-Null

Write-Host "Scheduled task installed: $taskName"
Write-Host "Schedule: daily at 18:00 local Windows time"

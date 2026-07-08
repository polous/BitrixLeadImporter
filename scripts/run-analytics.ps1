$ErrorActionPreference = 'Stop'

$root = Resolve-Path (Join-Path $PSScriptRoot '..')
$runner = Join-Path $root 'dist\bitrix-lead-analytics-runner.exe'
$logDir = Join-Path $root 'data\scheduled-analytics'
$logPath = Join-Path $logDir ('analytics-' + (Get-Date -Format 'yyyy-MM-dd') + '.log')

New-Item -ItemType Directory -Force -Path $logDir | Out-Null

if (-not (Test-Path $runner)) {
    throw "Runner not found: $runner. Build it with scripts\publish-analytics-runner.ps1 first."
}

"[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] Starting scheduled analytics." | Tee-Object -FilePath $logPath -Append
& $runner *>&1 | Tee-Object -FilePath $logPath -Append
$exitCode = $LASTEXITCODE
"[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] Finished scheduled analytics. ExitCode=$exitCode" | Tee-Object -FilePath $logPath -Append
exit $exitCode

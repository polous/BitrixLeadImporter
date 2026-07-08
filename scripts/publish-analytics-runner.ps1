$ErrorActionPreference = 'Stop'

$root = Resolve-Path (Join-Path $PSScriptRoot '..')
$localDotnet = 'C:\Development\.dotnet-sdk-9\dotnet.exe'
$dotnet = if (Test-Path $localDotnet) { $localDotnet } else { 'dotnet' }

& $dotnet publish (Join-Path $root 'tools\AnalyticsRunner\AnalyticsRunner.csproj') `
    -c Release `
    -o (Join-Path $root 'dist')

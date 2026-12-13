<#
.SYNOPSIS
Starts the supervised PC agent once, without creating a scheduled task.

.DESCRIPTION
Designed to be launched from the per-user Startup folder. It exits immediately
if a supervisor is already running, so repeated logons do not create duplicates.
The supervisor itself keeps the loopback backend and render agent alive.
#>
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$supervisor = 'C:\Users\Hq1\Documents\Monsu AI\scripts\start-pc-agent.ps1'
$currentPid = $PID

$existing = Get-CimInstance Win32_Process -ErrorAction SilentlyContinue |
    Where-Object {
        $_.ProcessId -ne $currentPid -and
        $_.Name -eq 'powershell.exe' -and
        $_.CommandLine -and
        $_.CommandLine -notmatch '\-Command' -and
        $_.CommandLine -match '\-File\s+"?[^"]*start-pc-agent\.ps1"?' -and
        $_.CommandLine -notlike '*ensure-pc-agent.ps1*'
    }

if ($existing) {
    Write-Host 'Monsu PC Agent supervisor is already running.'
    exit 0
}

Start-Process -FilePath 'powershell.exe' -ArgumentList @(
    '-NoProfile', '-ExecutionPolicy', 'Bypass', '-WindowStyle', 'Hidden', '-File', "`"$supervisor`""
) -WorkingDirectory 'C:\Users\Hq1\Documents\Monsu AI' -WindowStyle Hidden | Out-Null
Write-Host 'Monsu PC Agent supervisor started.'

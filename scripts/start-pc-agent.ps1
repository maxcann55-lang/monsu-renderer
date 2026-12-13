<#
.SYNOPSIS
Starts the loopback-only FastAPI renderer and the hosted render/generation agent.

.DESCRIPTION
No ngrok, tunnel, firewall rule or port forward is created. The Python backend
keeps listening on 127.0.0.1:8000 only. Logs are written to the per-user LOCALAPPDATA
tree, never inside the hosted frontend or any public web root.

To stop gracefully, create the file shown at startup (logs\stop.agent). The agent
finishes its current poll cycle, lets an active generation run finish, releases
any claim and exits; this watchdog then stops. Remove the file to start again
(the script also removes it on exit).
#>
[CmdletBinding()]
param([switch]$NoWatchdog)

$ErrorActionPreference = 'Stop'
$RepoRoot = Split-Path -Parent $PSScriptRoot
Set-Location $RepoRoot

# Use the interpreter that has the ODF/pandas dependencies installed. Set
# MONSU_PYTHON to override this on another machine.
$python = $env:MONSU_PYTHON
if (-not $python -and (Test-Path -LiteralPath 'C:\Python313\python.exe')) {
    $python = 'C:\Python313\python.exe'
}
if (-not $python) {
    $python = (Get-Command python -ErrorAction SilentlyContinue).Source
}
if (-not $python -or -not (Test-Path -LiteralPath $python)) {
    throw 'A usable Python interpreter was not found. Set MONSU_PYTHON.'
}

$logDir = if ($env:LOCALAPPDATA) {
    Join-Path $env:LOCALAPPDATA 'Monsu\logs'
} else {
    Join-Path $RepoRoot 'logs'
}
New-Item -ItemType Directory -Force -Path $logDir | Out-Null
$stopFile = Join-Path $logDir 'stop.agent'
if (Test-Path $stopFile) { Remove-Item $stopFile -Force }

function Test-LoopbackPort {
    param([int]$Port)
    # Verify the actual renderer health endpoint rather than only the socket.
    # A stale listener or a process still binding can otherwise make the
    # watchdog start duplicate backends on the same port.
    try {
        $response = Invoke-WebRequest -Uri "http://127.0.0.1:$Port/health" -TimeoutSec 2 -UseBasicParsing
        return ([int]$response.StatusCode -eq 200)
    } catch {
        return $false
    }
}

function Start-Backend {
    Write-Host 'Starting private backend on 127.0.0.1:8000 ...'
    $process = Start-Process -FilePath $python -ArgumentList @(
        '-m', 'uvicorn', 'backend_api.app:app', '--host', '127.0.0.1', '--port', '8000'
    ) -WorkingDirectory $RepoRoot -WindowStyle Hidden -PassThru `
        -RedirectStandardOutput (Join-Path $logDir 'backend.out.log') `
        -RedirectStandardError (Join-Path $logDir 'backend.err.log')
    for ($i = 0; $i -lt 60 -and -not (Test-LoopbackPort 8000); $i++) {
        Start-Sleep -Milliseconds 500
    }
    if (-not (Test-LoopbackPort 8000)) {
        throw 'The private backend did not start; see backend.err.log.'
    }
    return $process
}

function Start-Agent {
    Write-Host 'Starting PC render agent ...'
    return Start-Process -FilePath $python -ArgumentList @('-m', 'backend_api.render_agent') `
        -WorkingDirectory $RepoRoot -WindowStyle Hidden -PassThru `
        -RedirectStandardOutput (Join-Path $logDir 'agent.out.log') `
        -RedirectStandardError (Join-Path $logDir 'agent.err.log')
}

$env:MONSU_AGENT_STOP_FILE = $stopFile

if (-not (Test-LoopbackPort 8000)) { Start-Backend | Out-Null }
$agent = Start-Agent
Write-Host "PC render agent running. Logs: $logDir"
Write-Host "Create this file to stop gracefully: $stopFile"

if ($NoWatchdog) { exit 0 }

while (-not (Test-Path $stopFile)) {
    Start-Sleep -Seconds 5
    if ($agent.HasExited) {
        Write-Warning "Render agent exited (code $($agent.ExitCode)); restarting."
        $agent = Start-Agent
    }
    if (-not (Test-LoopbackPort 8000)) {
        Write-Warning 'Private backend is not listening; restarting it.'
        Start-Backend | Out-Null
    }
}

Write-Host 'Stop requested; waiting for the agent to finish its current job ...'
# A hosted generation job can run for 15+ minutes; give it enough time to upload
# outputs and report success before considering a forced stop.
if (-not $agent.HasExited) { $agent.WaitForExit(1800000) | Out-Null }
if (-not $agent.HasExited) {
    Write-Warning 'Agent did not finish its generation work within 30 minutes; forcing a stop.'
    Stop-Process -Id $agent.Id -Force
}
Remove-Item $stopFile -Force -ErrorAction SilentlyContinue
Write-Host 'PC render agent stopped.'

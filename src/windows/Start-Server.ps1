# Starts the add-in server hidden (no console window). Safe to run twice: it does nothing if already running.
# -Restart stops the running one first (used by install.ps1).
param([switch]$Restart)
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$node = Join-Path $root 'node\node.exe'
$running = Get-Process node -ErrorAction SilentlyContinue | Where-Object { $_.Path -eq $node }
if ($running -and $Restart) {
    $running | Stop-Process -Force
    Start-Sleep -Milliseconds 700
    $running = $null
}
if (-not $running) {
    Start-Process -FilePath $node -ArgumentList 'server.js' -WorkingDirectory $root -WindowStyle Hidden
}

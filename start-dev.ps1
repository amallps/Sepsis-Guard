# CareSense — Start Backend + Frontend
# Run this from: c:\Users\amala\OneDrive\Desktop\projectetyy
#
# Usage: .\start-dev.ps1

$BackendDir = "$PSScriptRoot\backend-caresense\caresense--main"
$FrontendDir = "$PSScriptRoot\frontend-caresense\Care-Sense-main"

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  CareSense Dev Environment Startup" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan

# --- Start Backend ---
Write-Host "`n[1/2] Starting CareSense FastAPI backend on http://127.0.0.1:8000 ..." -ForegroundColor Yellow

$prevPythonPath = $env:PYTHONPATH
$env:PYTHONPATH = "$BackendDir\src"
$backendProcess = Start-Process -PassThru -NoNewWindow `
  -FilePath "$BackendDir\.venv\Scripts\python.exe" `
  -ArgumentList "-m", "uvicorn", "caresense.api:create_app", "--factory", "--host", "127.0.0.1", "--port", "8000" `
  -WorkingDirectory $BackendDir
if ($null -eq $prevPythonPath) {
  Remove-Item Env:PYTHONPATH -ErrorAction SilentlyContinue
} else {
  $env:PYTHONPATH = $prevPythonPath
}

Write-Host "  Backend PID: $($backendProcess.Id)" -ForegroundColor Green

# Wait for backend health
Write-Host "  Waiting for backend to become healthy..." -ForegroundColor Gray
$healthy = $false
for ($i = 0; $i -lt 15; $i++) {
  Start-Sleep -Seconds 1
  try {
    $resp = Invoke-RestMethod -Uri "http://127.0.0.1:8000/health" -TimeoutSec 2 -ErrorAction Stop
    if ($resp.status -eq "ready") {
      $healthy = $true
      break
    }
  } catch { }
}

if ($healthy) {
  Write-Host "  Backend is READY (model_available=$($resp.model_available))" -ForegroundColor Green
} else {
  Write-Host "  WARNING: Backend did not respond within 15s. Check for errors." -ForegroundColor Red
}

# --- Start Frontend ---
Write-Host "`n[2/2] Starting CareSense React frontend on http://localhost:3000 ..." -ForegroundColor Yellow

$frontendProcess = Start-Process -PassThru -NoNewWindow `
  -FilePath "cmd.exe" `
  -ArgumentList "/c", "npm run dev" `
  -WorkingDirectory $FrontendDir

Write-Host "  Frontend PID: $($frontendProcess.Id)" -ForegroundColor Green

Write-Host "`n========================================" -ForegroundColor Cyan
Write-Host "  Frontend: http://localhost:3000" -ForegroundColor Green
Write-Host "  Backend:  http://127.0.0.1:8000" -ForegroundColor Green
Write-Host "  API Docs: http://127.0.0.1:8000/docs" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "`nPress Ctrl+C to stop both processes.`n" -ForegroundColor Gray

# Keep script alive until Ctrl+C
try {
  Wait-Process -Id $backendProcess.Id, $frontendProcess.Id -ErrorAction SilentlyContinue
} finally {
  Write-Host "`nShutting down..." -ForegroundColor Yellow
  Stop-Process -Id $backendProcess.Id -ErrorAction SilentlyContinue
  Stop-Process -Id $frontendProcess.Id -ErrorAction SilentlyContinue
  Write-Host "Done." -ForegroundColor Cyan
}


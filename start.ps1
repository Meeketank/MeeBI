$ErrorActionPreference = "Continue"
$Host.UI.RawUI.WindowTitle = "MeeBI Launcher"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path

function Write-Step($msg) { Write-Host "  $msg" -ForegroundColor Cyan }
function Write-OK($msg)   { Write-Host "  OK: $msg" -ForegroundColor Green }
function Write-Fail($msg) { Write-Host "  [ERROR] $msg" -ForegroundColor Red }

Write-Host ""
Write-Host "  ================================================================" -ForegroundColor Blue
Write-Host "     MeeBI  -  Spreadsheets, data models & reports (offline)" -ForegroundColor White
Write-Host "     Developed by Meeket Tank" -ForegroundColor Gray
Write-Host "  ================================================================" -ForegroundColor Blue
Write-Host ""

# 1. Node.js (the only requirement - everything runs in the browser)
Write-Step "[1/3] Checking Node.js..."
try {
    $v = node --version 2>&1
    Write-OK "Node.js $v"
} catch {
    Write-Fail "Node.js not found. Install the LTS version from https://nodejs.org"
    Start-Process "https://nodejs.org/en/download/"
    Read-Host "  Press Enter after installing Node.js, then re-run start.bat"
    exit 1
}

# 2. Dependencies
Write-Step "[2/3] Checking dependencies..."
if (-not (Test-Path "$root\node_modules\vite")) {
    Write-Host "       Running npm install (first time only, ~1 minute)..." -ForegroundColor Yellow
    Push-Location $root
    npm install
    $npmExit = $LASTEXITCODE
    Pop-Location
    if ($npmExit -ne 0) { Write-Fail "npm install failed. Check your internet connection."; Read-Host "  Press Enter to exit"; exit 1 }
}
Write-OK "Dependencies ready."

# 3. Start the app
Write-Step "[3/3] Starting MeeBI on http://localhost:5173 ..."
Start-Process -FilePath "cmd.exe" -ArgumentList @("/k", "npm run dev") -WorkingDirectory "$root" -WindowStyle Minimized
Start-Sleep -Seconds 6
Start-Process "http://localhost:5173"

Write-Host ""
Write-Host "   MeeBI is running at http://localhost:5173" -ForegroundColor Green
Write-Host "   Your workbooks are saved in the browser automatically." -ForegroundColor Gray
Write-Host "   Close the minimized 'npm run dev' window to stop MeeBI." -ForegroundColor Gray
Write-Host ""
Read-Host "  Press Enter to close this launcher"

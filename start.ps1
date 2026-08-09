$ErrorActionPreference = "Continue"
$Host.UI.RawUI.WindowTitle = "MeeBI Launcher"

# Detect script root
$root = Split-Path -Parent $MyInvocation.MyCommand.Path

function Write-Step($msg) { Write-Host "  $msg" -ForegroundColor Cyan }
function Write-OK($msg)   { Write-Host "  OK: $msg" -ForegroundColor Green }
function Write-Fail($msg) { Write-Host "  [ERROR] $msg" -ForegroundColor Red }

Write-Host ""
Write-Host "  ================================================================" -ForegroundColor Blue
Write-Host "     MeeBI  -  Private No-Code Business Data Analytics" -ForegroundColor White
Write-Host "     Developed by Meeket Tank" -ForegroundColor Gray
Write-Host "  ================================================================" -ForegroundColor Blue
Write-Host ""
Write-Host "  Project folder: $root" -ForegroundColor Gray
Write-Host ""

# ── 1. Python ─────────────────────────────────────────────────────
Write-Step "[1/5] Checking Python 3..."
try {
    $v = python --version 2>&1
    Write-OK $v
} catch {
    Write-Fail "Python 3 not found."
    Write-Host "       Install from: https://www.python.org/downloads/" -ForegroundColor Yellow
    Write-Host "       Tick 'Add Python to PATH' during install." -ForegroundColor Yellow
    Start-Process "https://www.python.org/downloads/"
    Read-Host "  Press Enter after installing Python, then re-run start.bat"
    exit 1
}

# ── 2. Python packages ────────────────────────────────────────────
Write-Step "[2/5] Installing Python backend packages..."
python -m pip install --upgrade pip --quiet --disable-pip-version-check 2>$null
python -m pip install -r "$root\backend\requirements.txt" --quiet --disable-pip-version-check
if ($LASTEXITCODE -ne 0) {
    Write-Fail "pip install failed. Check internet and backend\requirements.txt"
    Read-Host "  Press Enter to exit"
    exit 1
}
Write-OK "Python packages ready."

# ── 3. Node.js ────────────────────────────────────────────────────
Write-Step "[3/5] Checking Node.js..."
try {
    $v = node --version 2>&1
    Write-OK "Node.js $v"
} catch {
    Write-Fail "Node.js not found."
    Write-Host "       Install LTS from: https://nodejs.org/en/download/" -ForegroundColor Yellow
    Start-Process "https://nodejs.org/en/download/"
    Read-Host "  Press Enter after installing Node.js, then re-run start.bat"
    exit 1
}

# ── 4. npm install ────────────────────────────────────────────────
Write-Step "[4/5] Checking frontend dependencies..."
if (-not (Test-Path "$root\node_modules\vite")) {
    Write-Host "       Running npm install (first-time, may take ~1 min)..." -ForegroundColor Yellow
    Push-Location $root
    npm install
    $npmExit = $LASTEXITCODE
    Pop-Location
    if ($npmExit -ne 0) {
        Write-Fail "npm install failed. Check internet connection."
        Read-Host "  Press Enter to exit"
        exit 1
    }
    Write-OK "Frontend packages installed."
} else {
    Write-OK "node_modules already present."
}

# ── 5. Free ports 8000 and 5173 ───────────────────────────────────
Write-Step "[5/5] Clearing existing server processes..."
foreach ($port in @(8000, 5173)) {
    $lines = netstat -ano 2>$null | Select-String ":$port "
    foreach ($line in $lines) {
        $parts = ($line.Line.Trim() -split "\s+")
        $procId = $parts[-1]
        if ($procId -match "^\d+$" -and [int]$procId -gt 10) {
            taskkill /PID $procId /F 2>$null | Out-Null
            Write-Host "       Freed port $port (PID $procId)" -ForegroundColor Gray
        }
    }
}
Start-Sleep -Seconds 2

# ── Launch Backend ────────────────────────────────────────────────
Write-Host ""
Write-Step "Starting MeeBI Backend on port 8000..."
Start-Process -FilePath "python" `
    -ArgumentList @("-m", "uvicorn", "app.main:app", "--host", "127.0.0.1", "--port", "8000", "--reload") `
    -WorkingDirectory "$root\backend" `
    -WindowStyle Normal

Write-Host "       Waiting 5 seconds for backend to start..." -ForegroundColor Gray
Start-Sleep -Seconds 5

# Verify backend
$backOK = netstat -ano 2>$null | Select-String ":8000 "
if ($backOK) { Write-OK "Backend is UP at http://127.0.0.1:8000" }
else         { Write-Host "  [WARN] Backend may still be starting..." -ForegroundColor Yellow }

# ── Launch Frontend ───────────────────────────────────────────────
Write-Step "Starting MeeBI Frontend on port 5173..."
Start-Process -FilePath "cmd.exe" `
    -ArgumentList @("/k", "npm run dev") `
    -WorkingDirectory "$root" `
    -WindowStyle Normal

Write-Host "       Waiting 10 seconds for Vite to compile..." -ForegroundColor Gray
Start-Sleep -Seconds 10

# Verify frontend
$frontOK = netstat -ano 2>$null | Select-String ":5173 "
if ($frontOK) { Write-OK "Frontend is UP at http://localhost:5173" }
else          { Write-Host "  [WARN] Frontend may still be compiling..." -ForegroundColor Yellow }

# ── Open browser ──────────────────────────────────────────────────
Write-Step "Opening browser..."
Start-Process "http://localhost:5173"

Write-Host ""
Write-Host "  ================================================================" -ForegroundColor Blue
Write-Host "   MeeBI is RUNNING!" -ForegroundColor Green
Write-Host ""
Write-Host "   Backend  API : http://127.0.0.1:8000" -ForegroundColor White
Write-Host "   Frontend App : http://localhost:5173"  -ForegroundColor White
Write-Host ""
Write-Host "   Close the two server windows to stop MeeBI." -ForegroundColor Gray
Write-Host "   This window can be safely closed." -ForegroundColor Gray
Write-Host "  ================================================================" -ForegroundColor Blue
Write-Host ""
Read-Host "  Press Enter to close this launcher"
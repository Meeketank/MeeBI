@echo off
setlocal EnableDelayedExpansion
title MeeBI Launcher
color 0A

echo.
echo  ================================================================
echo     MeeBI  -  Private No-Code Business Data Analytics
echo     Developed by Meeket Tank
echo  ================================================================
echo.

:: Store script root (works with spaces in path)
set "ROOT=%~dp0"
if "%ROOT:~-1%"=="\" set "ROOT=%ROOT:~0,-1%"

echo  Project folder: %ROOT%
echo.

:: ---------------------------------------------------------------
:: STEP 1: Python check
:: ---------------------------------------------------------------
echo [1/5] Checking Python 3...
python --version >nul 2>&1
if errorlevel 1 (
    echo.
    echo  [!] Python 3 is NOT installed.
    echo      Please install Python 3.10 or later from:
    echo      https://www.python.org/downloads/
    echo      Make sure to check "Add Python to PATH" during install.
    echo.
    start "" "https://www.python.org/downloads/"
    pause
    exit /b 1
)
for /f "tokens=*" %%V in ('python --version 2^>^&1') do echo  OK: %%V

:: ---------------------------------------------------------------
:: STEP 2: Install Python packages
:: ---------------------------------------------------------------
echo.
echo [2/5] Installing Python backend packages...
python -m pip install --upgrade pip --quiet --disable-pip-version-check 2>nul
python -m pip install -r "%ROOT%\backend\requirements.txt" --quiet --disable-pip-version-check
if errorlevel 1 (
    echo.
    echo  [ERROR] Failed to install Python packages.
    echo          Ensure you have internet access.
    pause
    exit /b 1
)
echo  OK: Python packages ready.

:: ---------------------------------------------------------------
:: STEP 3: Node.js check
:: ---------------------------------------------------------------
echo.
echo [3/5] Checking Node.js...
node --version >nul 2>&1
if errorlevel 1 (
    echo.
    echo  [!] Node.js is NOT installed.
    echo      Please install Node.js 18 LTS or later from:
    echo      https://nodejs.org/en/download/
    echo.
    start "" "https://nodejs.org/en/download/"
    pause
    exit /b 1
)
for /f "tokens=*" %%V in ('node --version 2^>^&1') do echo  OK: Node.js %%V

:: ---------------------------------------------------------------
:: STEP 4: npm install (only if missing)
:: ---------------------------------------------------------------
echo.
echo [4/5] Checking frontend dependencies...
if not exist "%ROOT%\node_modules\vite" (
    echo  node_modules\vite not found. Running npm install...
    cd /d "%ROOT%"
    call npm install
    if errorlevel 1 (
        echo.
        echo  [ERROR] npm install failed. Check internet connection.
        pause
        exit /b 1
    )
    echo  OK: Frontend packages installed.
) else (
    echo  OK: node_modules found, skipping install.
)

:: ---------------------------------------------------------------
:: STEP 5: Kill any old servers on ports 8000 and 5173
:: ---------------------------------------------------------------
echo.
echo [5/5] Starting MeeBI servers...
echo.

echo  Clearing port 8000 (backend)...
for /f "tokens=5" %%P in ('netstat -ano 2^>nul ^| findstr /R ":8000 "') do (
    if not "%%P"=="0" (
        echo  Stopping old process PID %%P on port 8000
        taskkill /PID %%P /F >nul 2>&1
    )
)

echo  Clearing port 5173 (frontend)...
for /f "tokens=5" %%P in ('netstat -ano 2^>nul ^| findstr /R ":5173 "') do (
    if not "%%P"=="0" (
        echo  Stopping old process PID %%P on port 5173
        taskkill /PID %%P /F >nul 2>&1
    )
)

timeout /t 2 /nobreak >nul

:: ---------------------------------------------------------------
:: Launch backend
:: ---------------------------------------------------------------
echo  Starting Backend API on port 8000...
start "MeeBI-Backend" /D "%ROOT%\backend" cmd /k "python -m uvicorn app.main:app --host 127.0.0.1 --port 8000 --reload"

echo  Waiting for backend to start (4 sec)...
timeout /t 4 /nobreak >nul

:: ---------------------------------------------------------------
:: Launch frontend
:: ---------------------------------------------------------------
echo  Starting Frontend on port 5173...
start "MeeBI-Frontend" /D "%ROOT%" cmd /k "npm run dev"

echo  Waiting for Vite to compile (8 sec)...
timeout /t 8 /nobreak >nul

:: ---------------------------------------------------------------
:: Open browser
:: ---------------------------------------------------------------
echo  Opening http://localhost:5173 in browser...
start "" "http://localhost:5173"

echo.
echo  ================================================================
echo   MeeBI is NOW RUNNING!
echo.
echo   Backend  API : http://127.0.0.1:8000
echo   Frontend App : http://localhost:5173
echo.
echo   Two windows opened:
echo     - MeeBI-Backend  (close to stop API)
echo     - MeeBI-Frontend (close to stop UI)
echo.
echo   This launcher window can be closed safely.
echo  ================================================================
echo.
pause
@echo off
:: MeeBI Launcher - Double-click this to start MeeBI
:: Calls start.ps1 which handles all setup and server launch

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0start.ps1"

:: If PowerShell itself fails (not installed / policy error), show help
if errorlevel 1 (
    echo.
    echo  [ERROR] Could not launch start.ps1 via PowerShell.
    echo.
    echo  Make sure PowerShell is installed (it comes with Windows 7+).
    echo  If execution policy blocks it, run this in PowerShell as Admin:
    echo     Set-ExecutionPolicy RemoteSigned
    echo.
    pause
)
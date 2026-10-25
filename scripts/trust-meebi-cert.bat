@echo off
title Trust Meeket Tank Developer Certificate
echo ========================================================
echo Trusting Meeket Tank Developer Certificate for MeeBI...
echo ========================================================
powershell -NoProfile -ExecutionPolicy Bypass -Command "& '%~dp0sign-windows.ps1'"
echo.
echo Process complete. Windows SmartScreen will now recognize Meeket Tank as the verified publisher.
pause

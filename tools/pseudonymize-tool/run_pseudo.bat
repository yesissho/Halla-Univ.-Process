@echo off
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0pseudo_main.ps1" "%~1"
echo.
pause

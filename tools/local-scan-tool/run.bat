@echo off
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scan_folder.ps1" "%~1"
echo.
pause

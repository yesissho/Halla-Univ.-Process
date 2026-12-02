@echo off
setlocal
rem Quick Print launcher. Works from the install folder or from a copied folder.
set "APPDIR=%~dp0"
if exist "%APPDIR%runtime\pythonw.exe" if exist "%APPDIR%app.py" goto run
set "APPDIR=%LOCALAPPDATA%\EunQuickPrint\"
if exist "%APPDIR%runtime\pythonw.exe" if exist "%APPDIR%app.py" goto run
echo Quick Print is not installed on this PC.
echo Run Install.cmd first (internet connection required).
pause
exit /b 1
:run
start "" "%APPDIR%runtime\pythonw.exe" "%APPDIR%app.py"

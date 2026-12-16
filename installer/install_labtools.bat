@echo off
rem Double-click to set up the Lab Tools Excel button on this computer (close Excel first).
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0support\install_labtools.ps1"
echo.
pause

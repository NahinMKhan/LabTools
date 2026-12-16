@echo off
rem Double-click to remove the Lab Tools Excel button from this computer (close Excel first).
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0support\uninstall_labtools.ps1"
echo.
pause

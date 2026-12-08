@echo off

cd /d "%~dp0"

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "add_devices_from_list.ps1" -CollectionId "%~1"
REM Keep the window open if PowerShell failed unexpectedly (the script pauses on its own for errors it reports)
if %ERRORLEVEL% EQU 1 pause

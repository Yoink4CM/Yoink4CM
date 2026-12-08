@echo off

cd %~dp0

powershell.exe -executionpolicy bypass -file "yoink4cm_package_cleanup.ps1"
REM Keep the window open if PowerShell failed unexpectedly (the script pauses on its own for errors it reports)
if %ERRORLEVEL% EQU 1 pause


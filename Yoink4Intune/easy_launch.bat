@echo off

cd /d "%~dp0"

powershell.exe -ExecutionPolicy Bypass -File "yoink4intune.ps1"

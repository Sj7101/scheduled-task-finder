@echo off
setlocal
title Scheduled Task Finder
cd /d "%~dp0"

rem  Double-click to run with config.json.
rem  Or drag one of the .json files from the examples folder onto this file to run that search.

set "CONFIG=%~1"
if "%CONFIG%"=="" set "CONFIG=%~dp0config.json"

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Find-ScheduledTask.ps1" -ConfigPath "%CONFIG%" -AskBeforeStart

echo.
echo Press any key to close this window.
pause >nul

@echo off
rem Helper for testing conflicts, duplicates and deletes with throw-away ZZ-Test contacts (only touches contacts named ZZ-Test...).
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0tools\Test-Scenarios.ps1" %*
echo.
pause

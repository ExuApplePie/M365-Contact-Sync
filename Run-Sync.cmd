@echo off
rem Double-click to run a dry-run (changes nothing). Settings come from config.json.
rem To go live, run:  Run-Sync.cmd -Live   (control.json in the data folder must also allow it)
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Sync-Contacts.ps1" %*
echo.
pause

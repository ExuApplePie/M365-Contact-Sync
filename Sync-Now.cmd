@echo off
rem Double-click to sync your contacts (LIVE). Needs Turn-On-Live.cmd to have been run once on this PC.
rem Settings come from config.json. Works even when PowerShell scripts are blocked.
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Sync-Contacts.ps1" -Live %*
echo.
pause

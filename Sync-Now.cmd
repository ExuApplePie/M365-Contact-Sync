@echo off
rem Double-click to sync your contacts (LIVE). Needs app\Turn-On-Live.cmd to have been run once on this PC.
rem Settings come from app\config.json. Works even when PowerShell scripts are blocked.
cd /d "%~dp0app"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0app\Sync-Contacts.ps1" -Live %*
echo.
pause

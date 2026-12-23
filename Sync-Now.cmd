@echo off
rem Sync without the window: shows the changes and asks Y/N. (Contact-Sync.cmd does the same with buttons.) Needs app\Turn-On-Live.cmd once.
rem Settings come from app\config.json. Works even when PowerShell scripts are blocked.
cd /d "%~dp0app"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0app\Sync-Contacts.ps1" -Live %*
echo.
pause

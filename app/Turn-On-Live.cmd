@echo off
rem Run ONCE on each PC after a dry-run looked right: allows Sync-Now.cmd to change contacts.
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Sync-Contacts.ps1" -ArmLive
echo.
pause

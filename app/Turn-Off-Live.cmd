@echo off
rem Switches live runs off again (Sync-Now.cmd and the automatic sync then only do a test run).
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Sync-Contacts.ps1" -DisarmLive
echo.
pause

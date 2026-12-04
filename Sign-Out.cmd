@echo off
rem Forget the saved sign-in on this PC (you will be asked to sign in next time).
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Sync-Contacts.ps1" -SignOut
echo.
pause

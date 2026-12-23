@echo off
rem Put contacts back from an automatic backup (also available in the Contact Sync window).
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0tools\Restore-Contacts.ps1" %*
echo.
pause

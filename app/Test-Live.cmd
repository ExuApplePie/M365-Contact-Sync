@echo off
rem Automatic end-to-end test against two REAL mailboxes. It only sees and changes contacts whose name starts with ZZ-Auto.
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0tools\Test-Live.ps1" %*
echo.
pause

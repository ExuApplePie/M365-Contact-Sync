@echo off
rem Double-click for a TEST sync: it looks at everything and tells you what WOULD change, but changes nothing.
rem Settings come from app\config.json. (To go live, use Sync-Now.cmd after running app\Turn-On-Live.cmd once.)
cd /d "%~dp0app"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0app\Sync-Contacts.ps1" %*
echo.
pause

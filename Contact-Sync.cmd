@echo off
rem Double-click to open Contact Sync. "conhost --headless" runs it without a console window; -WindowStyle Hidden is ignored by Windows Terminal.
start "" conhost.exe --headless powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0app\ui\Contact-Sync.ps1"

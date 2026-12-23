@echo off
rem Double-click to open Contact Sync: see what would change, approve it, answer questions.
start "" powershell.exe -NoProfile -STA -WindowStyle Hidden -ExecutionPolicy Bypass -File "%~dp0app\ui\Contact-Sync.ps1"

@echo off
setlocal
rem WorkBuddy Checkin - launcher (auto install/repair the scheduled task, then open console)
start "" powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "%~dp0app\gui.ps1" -AutoInstall
@echo off
setlocal
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0..\app\workbuddy-checkin.ps1" -Now %*
echo.
echo Exit code: %ERRORLEVEL%
echo Log: %~dp0..\data\checkin.log
pause
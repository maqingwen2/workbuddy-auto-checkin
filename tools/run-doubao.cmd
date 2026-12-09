@echo off
setlocal
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0..\app\doubao-checkin.ps1" -Now %*
echo.
echo Exit code: %ERRORLEVEL%
echo Log: %~dp0..\data\doubao.log
pause
@echo off
setlocal
set "TASKNAME=WorkBuddyDailyCheckin"
schtasks /Delete /TN "%TASKNAME%" /F
schtasks /Delete /TN "WorkBuddyRetry" /F 2>nul
if errorlevel 1 (echo [WARN] Delete failed or task not found.) else (echo Deleted.)
pause
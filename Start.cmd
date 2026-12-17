@echo off
setlocal EnableExtensions DisableDelayedExpansion
if /i not "%~1"=="--minimized" (
    echo Starting the M365 Out of Office Manager PowerShell GUI...
    start "M365 Out of Office Manager" /min "%ComSpec%" /d /c ""%~f0" --minimized"
    exit /b
)
echo Starting the M365 Out of Office Manager PowerShell GUI...
echo Keep this window open while the application is running.
set "ps=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if not exist "%~dp0Start.ps1" goto incomplete
"%ps%" -NoLogo -NoProfile -STA -ExecutionPolicy RemoteSigned -File "%~dp0Start.ps1"
if not errorlevel 1 exit /b 0
echo.
echo Start fehlgeschlagen. Bitte die Meldung oben pruefen.
echo Startup failed. Check the message above.
goto failed

:incomplete
echo Start.ps1 fehlt. Bitte das gesamte ZIP-Archiv entpacken.
echo Start.ps1 is missing. Extract the entire ZIP archive.

:failed
pause
exit /b 1

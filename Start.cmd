@echo off
setlocal EnableExtensions DisableDelayedExpansion
set "ps=%ProgramFiles%\PowerShell\7\pwsh.exe"
if not exist "%ps%" for %%I in (pwsh.exe) do set "ps=%%~$PATH:I"
if not defined ps goto missing
if not exist "%~dp0Start.ps1" goto incomplete
"%ps%" -NoLogo -NoProfile -STA -Command "exit [int]($PSVersionTable.PSVersion.Major -lt 7)"
if errorlevel 1 goto missing
"%ps%" -NoLogo -NoProfile -STA -ExecutionPolicy RemoteSigned -File "%~dp0Start.ps1"
if not errorlevel 1 exit /b 0
echo.
echo Start fehlgeschlagen. Bitte die Meldung oben pruefen.
echo Startup failed. Check the message above.
goto failed

:missing
echo PowerShell 7 fehlt oder konnte nicht gestartet werden.
echo PowerShell 7 is missing or could not start.
echo https://aka.ms/install-powershell
goto failed

:incomplete
echo Start.ps1 fehlt. Bitte das gesamte ZIP-Archiv entpacken.
echo Start.ps1 is missing. Extract the entire ZIP archive.

:failed
pause
exit /b 1

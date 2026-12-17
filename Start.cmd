@echo off
setlocal EnableExtensions DisableDelayedExpansion
set "ps=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
set "OOF_ROOT=%~dp0"
if /i "%~1"=="--minimized" goto launch
if not exist "%~dp0Start.ps1" goto incomplete
echo Checking M365 Out of Office Manager files...
"%ps%" -NoProfile -NoLogo -Command ^
 "$ErrorActionPreference='Stop'; $expected=@{" ^
 "'Actions.ps1'='4B7F8044954092E9BEFF7C608D3649F9C6B8E39E56F6F57461314EFE53835CCB';" ^
 "'Core.ps1'='7626AED73DCD7BBD3BACD491B0E60275724CD454143F8907D6DF2F2355D34B14';" ^
 "'Exchange.ps1'='DE53BF61F2E572FDC5065381C4302761B362E5DB8763C6D99264D6C4BE0BD536';" ^
 "'Language.ps1'='C84D79B1547B1C6E0D1CD3EDCCAA25C0A399280098DFBED06385C989C010C831';" ^
 "'Start.ps1'='A28B785FB88B65CC425D4CB4E8E65A8E11C78831F2872FB62C11E391A9229AAB';" ^
 "'Main.xaml'='CF5CDDC98126BB9D6FF9BD5F2D6180D28A823C7B6EE6C8E362C9B81EEE06BC6C';" ^
 "}; $pending=@(); foreach($name in $expected.Keys) {" ^
 "  $path=Join-Path $env:OOF_ROOT $name; $item=Get-Item -LiteralPath $path;" ^
 "  if($item.Attributes -band [IO.FileAttributes]::ReparsePoint){throw ('Unexpected link: '+$name)};" ^
 "  if($name.EndsWith('.ps1') -and (Get-Item -LiteralPath $path -Stream Zone.Identifier -ErrorAction SilentlyContinue)){$pending+=$name}" ^
 "}; if(!$pending.Count){exit 0};" ^
 "function CheckFiles {$sha=[Security.Cryptography.SHA256]::Create(); foreach($name in $expected.Keys) {" ^
 "  $path=Join-Path $env:OOF_ROOT $name;" ^
 "  if(([BitConverter]::ToString($sha.ComputeHash([IO.File]::ReadAllBytes($path))).Replace('-','')) -ne $expected[$name]){throw ('SHA-256 mismatch: '+$name+'. Extract a fresh official ZIP.')}" ^
 "}; $sha.Dispose()}; CheckFiles; [array]::Sort($pending);" ^
 "Write-Host 'SHA-256 matches the file list in Start.cmd.';" ^
 "Write-Host ('Windows download mark / Download-Markierung: '+$pending.Count);" ^
 "foreach($name in $pending){Write-Host ('  - '+$name)};" ^
 "Write-Host 'Only continue if you trust this download. / Nur bei vertrauenswuerdiger Quelle fortfahren.';" ^
 "Write-Host 'Unblock listed scripts? / Aufgelistete Skripte zulassen? [Y/N] ' -NoNewline;" ^
 "if([Console]::ReadLine() -ne 'Y'){exit 2}; CheckFiles;" ^
 "foreach($name in $pending){Unblock-File -LiteralPath (Join-Path $env:OOF_ROOT $name)}"
if errorlevel 3 goto failed
if errorlevel 2 exit /b 2
if errorlevel 1 goto failed
if /i "%~1"=="--setup-only" exit /b 0
echo Starting the M365 Out of Office Manager PowerShell GUI...
start "M365 Out of Office Manager" /min "%ComSpec%" /d /c ""%~f0" --minimized"
exit /b

:launch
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

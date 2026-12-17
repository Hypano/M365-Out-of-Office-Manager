@echo off
setlocal EnableExtensions DisableDelayedExpansion
set "ps=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
set "OOF_ROOT=%~dp0"
if not exist "%~dp0Start.ps1" goto incomplete
echo Checking M365 Out of Office Manager files...
"%ps%" -NoProfile -NoLogo -Command ^
 "$ErrorActionPreference='Stop'; $expected=@{" ^
 "'Actions.ps1'='D1FA4D9A0742E2604E95F4ADD70F365DC515789FAFF44883977DC0EACB6DF75E';" ^
 "'Core.ps1'='C7E10150F813729F967A9B011BD4A1736A5F9B4706B93D0416DD2AC47C94638C';" ^
 "'Exchange.ps1'='DE53BF61F2E572FDC5065381C4302761B362E5DB8763C6D99264D6C4BE0BD536';" ^
 "'Language.ps1'='C84D79B1547B1C6E0D1CD3EDCCAA25C0A399280098DFBED06385C989C010C831';" ^
 "'Start.ps1'='4A75B279F5A0C965EF06F8301E2CD021F9EA68338CC09EF5ECFD94A8C3BDF353';" ^
 "'Main.xaml'='298E04A224EFD84E91406092243323B554B339A650B0052C3475AF3ADABE1D3E';" ^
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
echo Starting M365 Out of Office Manager...
echo Keep this window open while the application is running.
"%ps%" -NoProfile -NoLogo -Command "foreach($seconds in 3,2,1){Write-Host ('Minimizing in {0} s...' -f $seconds); Start-Sleep -Seconds 1}"
if errorlevel 1 goto failed
"%ps%" -NoLogo -NoProfile -STA -WindowStyle Minimized -ExecutionPolicy RemoteSigned -File "%~dp0Start.ps1"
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

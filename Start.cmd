@echo off
setlocal EnableExtensions DisableDelayedExpansion
set "ps=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
set "OOF_ROOT=%~dp0App"
if not exist "%~dp0App\Start.ps1" goto incomplete
echo Checking M365 Out of Office Manager files...
"%ps%" -NoProfile -NoLogo -Command ^
 "$ErrorActionPreference='Stop'; $expected=@{" ^
 "'Actions.ps1'='9D4ABC6941A3133CC25D0890A0C09C47FB6F4A683A1B7ABEC11D2694BA3D1D58';" ^
 "'Core.ps1'='6A12E6A2CBA9452805046BC0D430A6891896DAF05C0AC7E7A5404585F33347F3';" ^
 "'Exchange.ps1'='F9824178EF35B76B060CADF07AF3282E89D41CF8A712A9AB4C674F9221654FEE';" ^
 "'Language.ps1'='FA3D2A66CAC8A0233CF0265F3009A13438AC73234BF34D8A211F870E3C87CDF1';" ^
 "'Main.xaml'='7AECD893B4080A9387D9478D6D8B89E0A59C3C43EF13A258A5174262F2D74CC8';" ^
 "'Start.ps1'='E7D4F3053E5413C9725F324874AA531B6C9A474766E1C41C86F72329D45ACC05';" ^
 "'Templates.ps1'='72EAC119ADA87ED3C869BB94E25318CBEAA7A5EABD0A0456DDC82178C4B5F027';" ^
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
echo.
echo Starting M365 Out of Office Manager...
echo You can minimize this window. It closes when you exit the app.
echo Sie koennen dieses Fenster minimieren. Es schliesst sich mit der App.
echo.
"%ps%" -NoLogo -NoProfile -STA -ExecutionPolicy RemoteSigned -File "%~dp0App\Start.ps1"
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

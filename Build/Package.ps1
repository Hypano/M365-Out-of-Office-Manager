param([string]$Output=(Join-Path $PSScriptRoot '..\dist'))
$ErrorActionPreference='Stop'
$Output=[IO.Path]::GetFullPath($Output)
$root=Split-Path $PSScriptRoot
$null=[IO.Directory]::CreateDirectory($Output)
$stage=Join-Path $Output ([guid]::NewGuid().ToString())
$package=Join-Path $stage 'M365-OOF'
$null=[IO.Directory]::CreateDirectory($package)
foreach($folder in 'App','Languages','Templates','Templates_own'){
    $null=[IO.Directory]::CreateDirectory((Join-Path $package $folder))
}
foreach($file in 'Start.ps1','Core.ps1','Actions.ps1','Language.ps1','Templates.ps1','Exchange.ps1','Main.xaml'){
    Copy-Item -LiteralPath "$root/App/$file" -Destination "$package/App"
}
foreach($lang in 'de','en'){
    Copy-Item -LiteralPath "$root/Languages/$lang.json" -Destination "$package/Languages"
    $names=if($lang -eq 'de'){'Abwesenheit','Betriebsferien','Urlaub'}else{'Away','Office closure','Vacation'}
    foreach($name in $names){
        $dir="$package/Templates/$lang/$name"
        $null=[IO.Directory]::CreateDirectory($dir)
        foreach($file in 'internal.html','external.html'){
            Copy-Item -LiteralPath "$root/Templates/$lang/$name/$file" -Destination $dir
        }
    }
}
$hashes=Get-ChildItem "$package/App" -File | ForEach-Object {"$((Get-FileHash -LiteralPath $_.FullName).Hash) $($_.Name)"}
$hashes | Set-Content "$stage\manifest.txt" -Encoding ascii
$exe=Join-Path $package 'M365-OOF.exe'
& "$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /target:winexe /optimize+ "/out:$exe" "/resource:$stage\manifest.txt,files" /reference:System.Windows.Forms.dll "$PSScriptRoot\Launcher.cs"
if($LASTEXITCODE){throw 'Launcher build failed'}
$zip=Join-Path $Output 'M365-OOF-1.1.0.zip'
Compress-Archive -LiteralPath $package -DestinationPath $zip -Force
"$((Get-FileHash $zip).Hash.ToLowerInvariant())  $(Split-Path $zip -Leaf)" | Set-Content "$zip.sha256" -Encoding ascii
$package

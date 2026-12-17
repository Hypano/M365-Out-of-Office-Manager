$worker=[powershell]::Create()
$root=$PSScriptRoot
$busy=$false
function Confirm-Installation {
    $message=L 'Für die Anmeldung fehlt das Modul ExchangeOnlineManagement. Jetzt aus der PowerShell Gallery für dein Windows-Konto installieren und anschließend anmelden?' 'ExchangeOnlineManagement is required to sign in. Install it from the PowerShell Gallery for your Windows account and continue to sign in?'
    [Windows.MessageBox]::Show($window,$message,'Microsoft 365','YesNo','Question','No') -eq 'Yes'
}
function Ensure-Module {
    if(Get-Module -ListAvailable ExchangeOnlineManagement){return $true}
    if(!(Confirm-Installation)){return $false}
    $ui.Status.Text=L 'ExchangeOnlineManagement wird installiert …' 'Installing ExchangeOnlineManagement …'
    try{
        Exchange Install | Out-Null
        if(!(Get-Module -ListAvailable ExchangeOnlineManagement)){throw 'ExchangeOnlineManagement'}
    }catch{
        $hint=L 'Installation fehlgeschlagen. Alternativ in PowerShell ausführen' 'Installation failed. Alternatively run in PowerShell'
        throw "$hint`nInstall-Module ExchangeOnlineManagement -Scope CurrentUser`n`n$($_.Exception.GetBaseException().Message)"
    }
    $ui.Status.Text=L 'Anmeldung …' 'Signing in …'
    return $true
}
function Exchange($operation,$row){
    $phase=[hashtable]::Synchronized(@{SigningIn=$false})
    $previousState=$window.WindowState
    $minimized=$false
    $script:busy=$true
    $window.IsEnabled=$false
    try{
        $worker.Commands.Clear()
        $worker.Streams.Error.Clear()
        [void]$worker.AddScript({
            param($root,$operation,$row,$phase)
            $ErrorActionPreference='Stop'
            . "$root/Core.ps1"
            . "$root/Exchange.ps1"
            switch($operation){
                Install {
                    if(Get-Command Install-PSResource -ErrorAction Ignore){
                        if((Get-PSResourceRepository -Name PSGallery).Uri.AbsoluteUri.TrimEnd('/') -ne 'https://www.powershellgallery.com/api/v2'){throw 'PSGallery URL'}
                        Install-PSResource -Name ExchangeOnlineManagement -Repository PSGallery -Scope CurrentUser -TrustRepository -Confirm:$false -ErrorAction Stop
                    }else{
                        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
                        if((Get-PSRepository -Name PSGallery).SourceLocation.TrimEnd('/') -ne 'https://www.powershellgallery.com/api/v2'){throw 'PSGallery URL'}
                        Install-Module -Name ExchangeOnlineManagement -Repository PSGallery -Scope CurrentUser -Force -ErrorAction Stop
                    }
                }
                Open {Open-Session $phase}
                Write {Write-Reply $row}
                Close {if(Get-Module ExchangeOnlineManagement){Disconnect-ExchangeOnline -Confirm:$false}}
            }
        }).AddArgument($root).AddArgument($operation).AddArgument($row).AddArgument($phase)
        $job=$worker.BeginInvoke()
        while(!$job.IsCompleted){
            if($phase.SigningIn -and !$minimized){
                $ui.Status.Text=L 'Microsoft-Anmeldung …' 'Microsoft sign-in …'
                $window.WindowState='Minimized'
                $minimized=$true
            }elseif(!$phase.SigningIn -and $minimized){
                $window.WindowState=$previousState
                $minimized=$false
                $ui.Status.Text=L 'Postfächer werden geladen …' 'Loading mailboxes …'
            }
            [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([action]{},'Background')
            Start-Sleep -Milliseconds 30
        }
        try{$worker.EndInvoke($job)}catch{throw $_.Exception.GetBaseException().Message}
        if($worker.Streams.Error.Count){throw $worker.Streams.Error[0]}
    }finally{
        $script:busy=$false
        $window.IsEnabled=$true
        if($minimized){$window.WindowState=$previousState}
    }
}
$ui.Connect.Add_Click({Guard {
    $ui.Status.Text=L 'Bitte warten …' 'Please wait …'
    $ui.Progress.IsIndeterminate=$true
    try{
        if($live){
            Exchange Close
            $script:data=@(New-Demo)
            $script:live=$false
            $ui.Account.Text='DEMO · Offline'
        }else{
            if(!(Ensure-Module)){return}
            try{$session=Exchange Open}catch{try{Exchange Close}catch{}; throw}
            if(!$session.Account){throw 'Exchange / account'}
            $script:data=$session.Boxes
            $script:live=$true
            $ui.Account.Text="LIVE · $($session.Account)"
        }
        $selected.Clear()
        $ui.Search.Clear()
        Translate
    }finally{$ui.Progress.IsIndeterminate=$false; $ui.Status.Text=''}
}})
$window.Add_Closing({if($script:busy){$_.Cancel=$true}})
# Only render the limited markup produced by Convert-Reply. Never load a browser or external resources.
function Add-PreviewNodes($target,$node){
    foreach($child in $node.ChildNodes){
        if($child -is [Xml.XmlCharacterData]){
            $target.Inlines.Add([Windows.Documents.Run]::new($child.Value))
            continue
        }
        switch($child.LocalName){
            br {$target.Inlines.Add([Windows.Documents.LineBreak]::new()); continue}
            default {
                $part=[Windows.Documents.Span]::new()
                switch($child.LocalName){
                    strong {$part.FontWeight='Bold'}
                    em {$part.FontStyle='Italic'}
                    u {$part.TextDecorations=[Windows.TextDecorations]::Underline}
                    a {
                        $part.ToolTip=$child.GetAttribute('href')
                        $part.TextDecorations=[Windows.TextDecorations]::Underline
                    }
                    span {
                        if($child.GetAttribute('style') -match 'color:(#[0-9A-F]{6});font-size:(\d+)pt'){
                            $part.Foreground=[Windows.Media.BrushConverter]::new().ConvertFromString($Matches[1])
                            $part.FontSize=[double]$Matches[2]*4/3
                        }
                    }
                }
                Add-PreviewNodes $part $child
                $target.Inlines.Add($part)
            }
        }
    }
}
function Show-ReplyPreview($panel,$plan){
    $list=[Windows.Controls.ComboBox]::new()
    $list.Margin='0,0,0,10'
    $list.Padding=7
    $list.DisplayMemberPath='Email'
    $list.ItemsSource=@($plan)
    [Windows.Controls.DockPanel]::SetDock($list,'Top')
    [void]$panel.Children.Add($list)
    $reader=[Windows.Controls.RichTextBox]::new()
    $reader.IsReadOnly=$true
    $reader.VerticalScrollBarVisibility='Auto'
    $reader.Padding=14
    $reader.FontFamily='Calibri'
    $reader.FontSize=16
    $source=[Windows.Controls.CheckBox]::new()
    $source.Content=L 'HTML anzeigen' 'Show HTML'
    $source.Margin='0,0,0,8'
    [Windows.Controls.DockPanel]::SetDock($source,'Top')
    [void]$panel.Children.Add($source)
    $reader.Tag=$source
    $source.Tag=$list
    $source.Add_Click({Update-ReplyPreview $this.Tag})
    $list.Tag=$reader
    [void]$panel.Children.Add($reader)
    $list.Add_SelectionChanged({Update-ReplyPreview $this})
    $list.SelectedIndex=0
}
function Update-ReplyPreview($selector){
        $box=$selector.Tag
        $c=$selector.SelectedItem.Next
        $box.Document.Blocks.Clear()
        $existing=$selector.SelectedItem.Existing
        if($existing){
            $status=switch($c.AutoReplyState){
                Disabled {L 'Deaktiviert' 'Disabled'}
                Enabled {L 'Dauerhaft aktiv' 'Always on'}
                Scheduled {"{0:g} – {1:g}" -f $c.StartTime,$c.EndTime}
                default {L 'Einstellungen nicht verfügbar' 'Settings unavailable'}
            }
            if($c){$status+="  ·  $($ui.ExternalTab.Header): $($c.ExternalAudience)"}
            $box.Document.Blocks.Add([Windows.Documents.Paragraph]::new([Windows.Documents.Run]::new($status)))
            if(!$c){return}
        }
        foreach($n in 'External','Internal'){
            $html=$c[$n+'Message']
            if(!$html -and !$existing){continue}
            $heading=[Windows.Documents.Paragraph]::new([Windows.Documents.Run]::new($ui[$n+'Tab'].Header))
            $heading.FontWeight='Bold'
            $heading.Foreground='SteelBlue'
            $box.Document.Blocks.Add($heading)
            if($box.Tag.IsChecked){
                $code=[Windows.Documents.Paragraph]::new([Windows.Documents.Run]::new($html))
                $code.FontFamily='Consolas'
                $code.FontSize=13
                $box.Document.Blocks.Add($code)
                continue
            }
            if($existing){
                $text=Read-ExistingText $html
                $box.Document.Blocks.Add([Windows.Documents.Paragraph]::new([Windows.Documents.Run]::new($text)))
                continue
            }
            $doc=[Xml.XmlDocument]::new()
            $doc.PreserveWhitespace=$true
            $doc.XmlResolver=$null
            $doc.LoadXml($html)
            $paragraph=[Windows.Documents.Paragraph]::new()
            Add-PreviewNodes $paragraph $doc.DocumentElement.SelectSingleNode('body')
            $box.Document.Blocks.Add($paragraph)
        }
        $box.ScrollToHome()
}
function Read-ExistingText($html){
    if(!$html){return (L 'Kein Text gespeichert' 'No saved text')}
    $text=$html -replace '(?is)<(style|script|head)\b[^>]*>.*?</\1>',''
    $text=$text -replace '[\r\n]+',' ' -replace '(?i)</(div|li|tr)>','<br>'
    ((Plain $text) -replace '(\r?\n[ \t\u00a0]*){3,}',"`n`n").Trim()
}
$ui.Existing.Add_Click({Guard {
    $items=if($selected.Count){$selected.Values}else{Visible-Boxes}
    $rows=@(foreach($item in $items | Sort-Object Email){
        [pscustomobject]@{Email=$item.Email; Next=$item.Config; Existing=$true}
    })
    if(!$rows.Count){throw (L 'Keine Treffer' 'No matches')}
    Review $rows $true $false
}})
function Review($plan,$preview,$restore){
    $dialog=[Windows.Window]::new()
    $dialog.Owner=$window
    $dialog.WindowStartupLocation='CenterOwner'
    $dialog.Title=$ui.Account.Text+' · '+$(if($restore){$ui.Restore.Content}else{$ui.Preview.Content})
    if($plan[0].Existing){$dialog.Title=$ui.Account.Text+' · '+$ui.Existing.Content}
    $dialog.Width=680
    $dialog.Height=510
    $panel=[Windows.Controls.DockPanel]::new()
    $panel.Margin=16
    $dialog.Content=$panel
    $ok=[Windows.Controls.Button]::new()
    $ok.Content=if($preview){L 'Schließen' 'Close'}elseif($live){L 'In Exchange ändern' 'Apply to Exchange'}else{L 'Simulieren' 'Simulate'}
    $ok.Padding='12,8'
    $ok.Add_Click({$dialog.DialogResult=$true})
    [Windows.Controls.DockPanel]::SetDock($ok,'Bottom')
    [void]$panel.Children.Add($ok)
    if($preview -and ($plan[0].Existing -or $plan[0].Next.AutoReplyState -ne 'Disabled')){
        Show-ReplyPreview $panel $plan
        [void]$dialog.ShowDialog()
        return
    }
    $force=[Windows.Controls.CheckBox]::new()
    $force.Margin='0,10'
    $force.Content=L 'Geschützte Einträge überschreiben (sonst überspringen)' 'Overwrite protected entries (otherwise skipped)'
    if(!$preview){
        [Windows.Controls.DockPanel]::SetDock($force,'Bottom')
        [void]$panel.Children.Add($force)
    }
    $view=[Windows.Controls.TextBox]::new()
    $view.IsReadOnly=$true
    $view.VerticalScrollBarVisibility='Auto'
    $view.TextWrapping='Wrap'
    $view.Padding=12
    $view.Text=(@(foreach($row in $plan){
        $c=$row.Next
        $warning=if($row.Changed){L '⚠ Zwischenzeitlich geändert' '⚠ Changed since backup'}elseif(Test-Protected $row.Before){L '⚠ Geschützt' '⚠ Protected'}
        $schedule=''
        if($c.AutoReplyState -eq 'Scheduled'){
            $zone=if($restore){[TimeZoneInfo]::Local}else{$ui.Zone.Tag}
            $startAt=[TimeZoneInfo]::ConvertTime([datetime]$c.StartTime,$zone)
            $endAt=[TimeZoneInfo]::ConvertTime([datetime]$c.EndTime,$zone)
            $schedule="{0:g} – {1:g} · {2}" -f $startAt,$endAt,$zone.DisplayName
        }
        "$($row.Email)   $warning`n$($row.Before.AutoReplyState) → $($c.AutoReplyState)   $schedule   $($c.ExternalAudience)`n$($ui.InternalTab.Header) · $(Plain $c.InternalMessage)`n$($ui.ExternalTab.Header) · $(Plain $c.ExternalMessage)`n"
    }) -join "`n")
    [void]$panel.Children.Add($view)
    if($dialog.ShowDialog() -and !$preview){$force.IsChecked}
}
function Apply-Plan($plan,$restore){
    $overwrite=Review $plan $false $restore
    if($null -eq $overwrite){return}
    $todo=@($plan | Where-Object {$overwrite -or (!($_.Changed) -and !(Test-Protected $_.Before))})
    $path=$null
    if($ui.Backup.IsChecked -and $todo.Count){
        $path=Pick $true 'oof'
        if(!$path){return}
        $snapshot=@{Account=$ui.Account.Text; Rows=$todo}
        $snapshot | Export-Clixml -LiteralPath $path -Depth 8
    }
    $errors=@()
    $ui.Progress.Value=0
    $ui.Progress.Maximum=[Math]::Max(1,[int]$todo.Count)
    foreach($row in $todo){
        $ui.Status.Text=$row.Email
        $box=$data | Where-Object Email -eq $row.Email
        try{
            if(!$row.Before){throw 'Unknown state'}
            if($live){$box.Config=Exchange Write $row}
            else{
                $box.Config=$box.Config.Clone()
                foreach($key in $row.Next.Keys){$box.Config[$key]=$row.Next[$key]}
            }
            $row.Next=$box.Config
        }catch{$errors+="$($row.Email) · $($_.Exception.Message)"}
        $ui.Progress.Value++
    }
    Refresh-List
    $ui.Status.Text="OK $($todo.Count-$errors.Count) · "+(L 'Übersprungen' 'Skipped')+" $($plan.Count-$todo.Count) · "+(L 'Fehler' 'Errors')+" $($errors.Count)"
    if($errors){[void][Windows.MessageBox]::Show(($errors -join "`n"))}
    if($path){$snapshot | Export-Clixml -LiteralPath $path -Depth 8}
}
$ui.Preview.Add_Click({Guard {Review @(New-Plan) $true $false}})
$ui.Apply.Add_Click({Guard {Apply-Plan @(New-Plan) $false}})
$ui.Restore.Add_Click({Guard {
    $path=Pick $false 'oof'
    if(!$path){return}
    $saved=Import-Clixml -LiteralPath $path
    if($saved.Account -ne $ui.Account.Text){throw 'Account / demo mismatch'}
    $plan=foreach($item in $saved.Rows){
        $box=$data | Where-Object Email -eq $item.Email
        if(!$box.Config){throw "Mailbox / $($item.Email)"}
        [pscustomobject]@{Email=$box.Email; Before=$box.Config; Next=$item.Before; Changed=((Get-Fingerprint $box.Config) -cne (Get-Fingerprint $item.Next))}
    }
    Apply-Plan @($plan) $true
}})

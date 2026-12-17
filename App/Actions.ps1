$worker=[powershell]::Create()
$root=$PSScriptRoot
$busy=$false
function Confirm-Installation {
    $message=L 'ExchangeOnlineManagement is required to sign in. Install it from the PowerShell Gallery for your Windows account and continue to sign in?'
    [Windows.MessageBox]::Show($window,$message,'Microsoft 365','YesNo','Question','No') -eq 'Yes'
}
function Ensure-Module {
    if(Get-Module -ListAvailable ExchangeOnlineManagement){return $true}
    if(!(Confirm-Installation)){return $false}
    $ui.Status.Text=L 'Installing ExchangeOnlineManagement …'
    try{
        Exchange Install | Out-Null
        if(!(Get-Module -ListAvailable ExchangeOnlineManagement)){throw 'ExchangeOnlineManagement'}
    }catch{
        $hint=L 'Installation failed. Alternatively run in PowerShell'
        throw "$hint`nInstall-Module ExchangeOnlineManagement -Scope CurrentUser`n`n$($_.Exception.GetBaseException().Message)"
    }
    $ui.Status.Text=L 'Signing in …'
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
                $ui.Status.Text=L 'Microsoft sign-in …'
                $window.WindowState='Minimized'
                $minimized=$true
            }elseif(!$phase.SigningIn -and $minimized){
                $window.WindowState=$previousState
                $minimized=$false
                $ui.Status.Text=L 'Loading mailboxes …'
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
$loadTimer=[Windows.Threading.DispatcherTimer]::new()
$loadTimer.Interval=[timespan]::FromMilliseconds(400)
function Start-Details {
    if(!$data.Count){return}
    $script:detailQueue=[Collections.Concurrent.ConcurrentQueue[object]]::new()
    $worker.Commands.Clear()
    $worker.Streams.Error.Clear()
    [void]$worker.AddScript({
        param($dir,$items,$queue)
        . "$dir/Exchange.ps1"
        Read-Details $items $queue
    }).AddArgument($root).AddArgument($data).AddArgument($detailQueue)
    $script:loadJob=$worker.BeginInvoke()
    $script:busy=$true
    $ui.Apply.IsEnabled=$ui.Connect.IsEnabled=$ui.Restore.IsEnabled=$ui.All.IsEnabled=$false
    $ui.Progress.Maximum=$data.Count
    $ui.Progress.Value=0
    $ui.Status.Text=L 'Loading mailboxes …'
    $loadTimer.Start()
}
function Receive-Details {
    $finished=$loadJob.IsCompleted
    $entry=$null
    $changed=$false
    while($detailQueue.TryDequeue([ref]$entry)){
        $entry.Box.Config=$entry.Config
        $entry.Box.FirstName=$entry.First
        $entry.Box.LastName=$entry.Last
        $entry.Box.Loading=$false
        if(!$ui.StateFilter.SelectedIndex -and $rowLookup.ContainsKey($entry.Box.Email)){
            $index=$rowLookup[$entry.Box.Email]
            $row=New-MailboxRow $entry.Box
            $ui.Rows.Children.RemoveAt($index)
            $ui.Rows.Children.Insert($index,$row)
        }
        $ui.Progress.Value++
        $changed=$true
    }
    if($finished){
        $loadTimer.Stop()
        try{$null=$worker.EndInvoke($loadJob)}
        catch{$failure=$_.Exception.GetBaseException().Message}
        finally{
            $script:busy=$false
            $ui.Apply.IsEnabled=$ui.Connect.IsEnabled=$ui.Restore.IsEnabled=$ui.All.IsEnabled=$true
            foreach($item in $data){$item.Loading=$false}
        }
        $missing=@($data | Where-Object {!$_.Config}).Count
        $ui.Status.Text="$(L 'Mailboxes'): $($data.Count) · $(L 'Unavailable'): $missing $failure"
    }else{
        $ui.Status.Text="$(L 'Loading mailboxes …') $($ui.Progress.Value) / $($data.Count)"
    }
    if(($changed -and $ui.StateFilter.SelectedIndex) -or $finished){Refresh-List}
}
$loadTimer.Add_Tick({Receive-Details})
$ui.Connect.Add_Click({Guard {
    $ui.Status.Text=L 'Please wait …'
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
    if($live){Start-Details}
}})
$window.Add_Closing({if($script:busy){$_.Cancel=$true}})
# Only render the limited markup produced by Convert-Reply. Never load a browser or external resources.
function Add-PreviewNodes($target,$node,$depth=0){
    if($depth -gt 32){throw (L 'Unsupported template HTML')}
    foreach($child in $node.ChildNodes){
        if($child -is [Xml.XmlCharacterData]){
            $target.Inlines.Add([Windows.Documents.Run]::new($child.Value))
            continue
        }
        if($child.LocalName -notin 'br','span','strong','em','u','a','p','b','i','div','table','tbody','tr','td','th','img','hr'){throw (L 'Unsupported template HTML')}
        switch($child.LocalName){
            img {
                $alt=$child.GetAttribute('alt')
                $run=[Windows.Documents.Run]::new(" [▧ $alt] ")
                $run.ToolTip=$child.GetAttribute('src')
                $target.Inlines.Add($run)
                continue
            }
            hr {$target.Inlines.Add([Windows.Documents.Run]::new("`n────────────`n"));continue}
            br {$target.Inlines.Add([Windows.Documents.LineBreak]::new()); continue}
            default {
                $part=[Windows.Documents.Span]::new()
                switch($child.LocalName){
                    b {$part.FontWeight='Bold'}
                    i {$part.FontStyle='Italic'}
                    strong {$part.FontWeight='Bold'}
                    em {$part.FontStyle='Italic'}
                    u {$part=[Windows.Documents.Underline]::new()}
                    a {
                        $url=$child.GetAttribute('href')
                        if($url -notmatch '^(https?://|mailto:|tel:)'){throw (L 'Unsupported template HTML')}
                        $part=[Windows.Documents.Hyperlink]::new()
                        if($url -notmatch '\{'){$part.NavigateUri=$url}
                        $part.ToolTip=$url
                        $part.TextDecorations=[Windows.TextDecorations]::Underline
                    }
                    span {
                        if($child.GetAttribute('style') -match 'color:(#[0-9A-F]{6});font-size:(\d+)pt'){
                            $part.Foreground=[Windows.Media.BrushConverter]::new().ConvertFromString($Matches[1])
                            $part.FontSize=[double]$Matches[2]*4/3
                        }
                    }
                }
                Add-PreviewNodes $part $child ($depth+1)
                $target.Inlines.Add($part)
                if($child.LocalName -in 'p','div','tr'){$target.Inlines.Add([Windows.Documents.LineBreak]::new())}
                if($child.LocalName -in 'td','th'){$target.Inlines.Add([Windows.Documents.Run]::new('    '))}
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
    $source.Content=L 'Show HTML'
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
                Disabled {L 'Disabled'}
                Enabled {L 'Always on'}
                Scheduled {"{0:g} – {1:g}" -f $c.StartTime,$c.EndTime}
                default {L 'Settings unavailable'}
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
                $text=Format-StoredReply $html
                $paragraph=[Windows.Documents.Paragraph]::new()
                while($text.Inlines.Count){
                    $run=$text.Inlines.FirstInline
                    $text.Inlines.Remove($run)
                    $paragraph.Inlines.Add($run)
                }
                $box.Document.Blocks.Add($paragraph)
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
$ui.Existing.Add_Click({Guard {
    $items=if($selected.Count){$selected.Values}else{Visible-Boxes}
    $rows=@(foreach($item in $items | Sort-Object Email){
        [pscustomobject]@{Email=$item.Email; Next=$item.Config; Existing=$true}
    })
    if(!$rows.Count){throw (L 'No matches')}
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
    $ok.Content=if($preview){L 'Close'}elseif($live){L 'Apply to Exchange'}else{L 'Simulate'}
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
    $force.Content=L 'Overwrite protected entries (otherwise skipped)'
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
        $warning=if($row.Changed){L '⚠ Changed since backup'}elseif(Test-Protected $row.Before){L '⚠ Protected'}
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
    $ui.Status.Text="OK $($todo.Count-$errors.Count) · "+(L 'Skipped')+" $($plan.Count-$todo.Count) · "+(L 'Errors')+" $($errors.Count)"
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

# Render a bounded subset of Exchange HTML as inert WPF text. No external resources.
function Format-StoredReply($html,$limit=12000){
    $view=[Windows.Controls.TextBlock]::new()
    $view.TextWrapping='Wrap'
    $view.FontSize=14
    $raw=([string]$html)
    $raw=$raw.Substring(0,[Math]::Min(64000,$raw.Length)) -replace '(?is)<(style|script|head)\b[^>]*>.*?</\1>',''
    $stack=[Collections.Stack]::new()
    $style=@{}
    $length=0
    $breaks=0
    foreach($token in [regex]::Matches($raw,'<[^>]*>|[^<]+')){
        $t=$token.Value
        if($t -match '^<(/?)([\w]+)\b'){
            $closing=$Matches[1]
            $tag=$Matches[2]
            if($tag -eq 'br'){$breaks++; continue}
            if($tag -in 'div','p','li','tr' -and $length){$breaks=[Math]::Max(1,$breaks)}
            if($tag -notin 'strong','b','i','em','u','span','font','p','div','a'){continue}
            if($closing){
                if($stack.Count){$style=$stack.Pop()}
                continue
            }
            $stack.Push($style)
            $style=$style.Clone()
            if($tag -in 'b','strong' -or $t -match 'font-weight:\s*(bold|[6-9]00)'){$style.FontWeight='Bold'}
            if($tag -in 'i','em' -or $t -match 'font-style:\s*italic'){$style.FontStyle='Italic'}
            if($tag -in 'u','a' -or $t -match 'text-decoration:\s*underline'){$style.TextDecorations=[Windows.TextDecorations]::Underline}
            if($t -match '(?<![-\w])color\s*[:=]\s*["'']?(#[a-f0-9]{6}|#[a-f0-9]{3}|[a-z]+)\b'){
                try{$style.Foreground=[Windows.Media.BrushConverter]::new().ConvertFromString($Matches[1])}catch{}
            }
            if($t -match 'font-size:\s*(\d{1,2})(pt|px)'){
                $size=[double]$Matches[1]
                if($Matches[2] -eq 'pt'){$size*=4/3}
                $style.FontSize=[Math]::Max(10.0,[Math]::Min(22.0,$size))
            }
            continue
        }
        $v=[Net.WebUtility]::HtmlDecode(($t -replace '\s+',' '))
        if(!$v.Trim() -and $breaks){continue}
        if($length -and $breaks){$v=("`n"*[Math]::Min(2,$breaks))+$v}
        $breaks=0
        $cut=$length+$v.Length -gt $limit
        if($cut){$v=$v.Substring(0,$limit-$length)+'…'}
        $run=[Windows.Documents.Run]::new($v)
        foreach($key in $style.Keys){$run.$key=$style[$key]}
        $view.Inlines.Add($run)
        $length+=$v.Length
        if($cut){break}
    }
    if(!$length){$view.Text=L 'No saved text'}
    $view
}
function New-ReplyHint($item){
    $panel=[Windows.Controls.StackPanel]::new()
    $panel.Width=348
    $c=$item.Config
    $title=[Windows.Controls.TextBlock]::new()
    $title.Text=$item.Email
    if($c.AutoReplyState -eq 'Scheduled'){$title.Text+="`n{0:g} – {1:g}" -f $c.StartTime,$c.EndTime}
    $title.FontWeight='SemiBold'
    [void]$panel.Children.Add($title)
    foreach($n in 'External','Internal'){
        if($n -eq 'External' -and $c.ExternalAudience -eq 'None'){continue}
        $label=[Windows.Controls.TextBlock]::new()
        $label.Text=$ui[$n+'Tab'].Header
        $label.Margin='0,7,0,2'
        $label.Foreground='SteelBlue'
        [void]$panel.Children.Add($label)
        $text=Format-StoredReply $c[$n+'Message'] 240
        $text.MaxHeight=96
        $text.TextTrimming='CharacterEllipsis'
        [void]$panel.Children.Add($text)
    }
    $panel
}

param([switch]$Test)
$ErrorActionPreference='Stop'
Add-Type -AssemblyName PresentationFramework,Microsoft.VisualBasic
. "$PSScriptRoot/Core.ps1"
[xml]$xml=Get-Content "$PSScriptRoot/Main.xaml" -Raw
$window=[Windows.Markup.XamlReader]::Load([Xml.XmlNodeReader]::new($xml))
$ui=@{}
foreach($node in $xml.SelectNodes('//*[@Name]')){$ui[$node.Name]=$window.FindName($node.Name)}
$de=[cultureinfo]::CurrentUICulture.Name.StartsWith('de')
$live=$false
$data=@(New-Demo)
$selected=@{}
$ui.Start.SelectedDate=[datetime]::Today.AddDays(1)
$ui.End.SelectedDate=[datetime]::Today.AddDays(8)
function Set-Zone($zone){
    $ui.Zone.Tag=$zone
    $ui.ZoneName.Text=$zone.DisplayName
    $ui.ZoneName.ToolTip=$zone.DisplayName
}
Set-Zone ([TimeZoneInfo]::Local)
$ui.Zone.Add_Click({
    $picker=[Windows.Window]::new()
    $picker.Owner=$window
    $picker.Title=$ui.Zone.ToolTip
    $picker.WindowStartupLocation='CenterOwner'
    $picker.Width=540
    $picker.Height=400
    $panel=[Windows.Controls.DockPanel]::new()
    $picker.Content=$panel
    $list=[Windows.Controls.ListBox]::new()
    $list.DisplayMemberPath='DisplayName'
    $list.ItemsSource=[TimeZoneInfo]::GetSystemTimeZones()
    $list.SelectedValuePath='Id'
    $list.SelectedValue=$ui.Zone.Tag.Id
    $list.Add_Loaded({$this.ScrollIntoView($this.SelectedItem)})
    $ok=[Windows.Controls.Button]::new()
    $ok.IsDefault=$true
    $ok.Content='OK'
    $ok.Padding=6
    $ok.Add_Click({$picker.DialogResult=$true})
    $list.Add_MouseDoubleClick({$picker.DialogResult=$true})
    $picker.Add_PreviewKeyDown({if($_.Key -eq 'Escape'){$picker.DialogResult=$false}})
    [Windows.Controls.DockPanel]::SetDock($ok,'Bottom')
    [void]$panel.Children.Add($ok)
    [void]$panel.Children.Add($list)
    if($picker.ShowDialog() -and $list.SelectedItem){Set-Zone $list.SelectedItem}
})
$ui.Grip.Add_DragDelta({
    $ui.Internal.Height=$ui.External.Height=[Math]::Max(100.0,[Math]::Min(1200.0,$ui.External.Height+$_.VerticalChange))
})
$ui.Bold.FontWeight='Bold'
$ui.Italic.FontStyle='Italic'
function L($g,$e){if($script:de){$g}else{$e}}
function Editor {$ui.Tabs.SelectedItem.Content}
function Update-Count {
    $ui.Responses.Text=L 'Automatische Antwort' 'Automatic reply'
    if($selected.Count -gt 1){$ui.Responses.Text=L "Gemeinsamer Entwurf · $($selected.Count) Postfächer" "Shared draft · $($selected.Count) mailboxes"}
    $ui.Count.Text="$($selected.Count) / $($data.Count) "+(L 'ausgewählt' 'selected')}
function Visible-Boxes {
    $q=$ui.Search.Text
    $data | Where-Object {(!$ui.Filter.SelectedIndex -or $_.Type -eq $ui.Filter.SelectedIndex) -and "$($_.DisplayName) $($_.Email)" -match [regex]::Escape($q)}
}
function Refresh-List {
    $ui.Rows.Children.Clear()
    foreach($box in Visible-Boxes){
        $cb=[Windows.Controls.CheckBox]::new()
        $cb.Margin='4,9'
        $cb.Tag=$box
        $cb.IsEnabled=$null -ne $box.Config
        $cb.IsChecked=$selected.ContainsKey($box.Email)
        $state=switch($box.Config.AutoReplyState){
            Disabled {L 'Aus' 'Off'}
            Enabled {L 'Aktiv' 'On'}
            Scheduled {if(Test-Protected $box.Config){L 'Zeitplan' 'Scheduled'}else{L 'Beendet' 'Expired'}}
            default {'?'}
        }
        $cb.Content="$($box.DisplayName) · $state`n$($box.Email)"
        $hint=$box.Email
        if($box.Config.AutoReplyState -eq 'Scheduled'){
            $hint+="`n{0:g} – {1:g}" -f $box.Config.StartTime,$box.Config.EndTime
        }
        if($box.Config.AutoReplyState -in 'Scheduled','Enabled'){
            $excerpt=((Plain $box.Config.ExternalMessage) -replace '\s+',' ').Trim()
            if($excerpt.Length -gt 140){$excerpt=$excerpt.Substring(0,137)+'…'}
            if($excerpt){$hint+="`n$excerpt"}
        }
        $cb.ToolTip=[Windows.Controls.TextBlock]@{Text=$hint; MaxWidth=330; TextWrapping='Wrap'}
        $cb.Add_Click({
            if($this.IsChecked){$selected[$this.Tag.Email]=$this.Tag}else{$selected.Remove($this.Tag.Email)}
            Update-Count
        })
        [void]$ui.Rows.Children.Add($cb)
    }
    if(!$ui.Rows.Children.Count){[void]$ui.Rows.Children.Add((L 'Keine Treffer' 'No matches'))}
    Update-Count
}
function Plain($html){[Net.WebUtility]::HtmlDecode(($html -replace '(?i)<br[^>]*>|</p>',"`n" -replace '<[^>]*>',''))}
function Translate {
    $ui.Existing.Content=L 'Bestehende Antworten' 'Existing replies'
    $ui.Zone.ToolTip=L 'Zeitzone wählen' 'Choose time zone'
    $ui.Grip.ToolTip=L 'Ziehen, um die Texthöhe zu ändern' 'Drag to resize editor'
    $ui.Palette.Content=L 'Farbe …' 'Color …'
    $ui.Paint.ToolTip=L 'Hex-Farbe anwenden' 'Apply hex color'
    $ui.TitleText.Text=L 'Abwesenheitsmanager' 'Automatic replies'
    $ui.FindLabel.Text=$ui.Search.ToolTip=L 'Name oder E-Mail suchen' 'Find name or email'
    $ui.Backup.ToolTip=L 'Unverschlüsselte .oof-Datei zur späteren Wiederherstellung' 'Unencrypted .oof file for later restore'
    $ui.Connect.Content=if($live){L 'Trennen' 'Disconnect'}else{L 'Verbinden' 'Connect'}
    foreach($pair in @('Boxes|Postfächer|Mailboxes','Period|Zeitraum|Schedule','StartLabel|Beginn|Start','EndLabel|Ende|End','Responses|Automatische Antwort|Automatic reply','All|Alle sichtbaren|All visible','None|Keine|Clear all','Preview|Vorschau|Preview','Apply|Prüfen und übernehmen|Review and apply','Save|Vorlage speichern|Save template','Load|Vorlage laden|Load template','Backup|Bisherige Antworten und Zeitpläne sichern|Back up previous replies and schedules','Restore|Wiederherstellen|Restore','Clear|Format löschen|Clear style','Link|Link|Link','InternalTab|Intern|Internal','ExternalTab|Extern|External')){
        $n,$g,$e=$pair.Split('|')
        $c=$ui[$n]
        $prop=if($c -is [Windows.Controls.TextBlock]){'Text'}elseif($n.EndsWith('Tab')){'Header'}else{'Content'}
        $c.$prop=L $g $e
    }
    foreach($line in 'Filter|Alle Typen;Benutzer;Freigegeben|All types;User;Shared','Mode|Zeitplan;Dauerhaft;Deaktivieren|Scheduled;Always on;Disable','Audience|Extern · Alle;Extern · Kontakte;Nur intern|External · All;External · Contacts;Internal only'){
        $n,$g,$e=$line.Split('|')
        foreach($i in 0..2){$ui[$n].Items[$i].Content=(L $g $e).Split(';')[$i]}
    }
    Refresh-List
}
function Guard([scriptblock]$action){
    try{& $action}catch{[void][Windows.MessageBox]::Show($window,$_.Exception.Message,'M365','OK','Warning')}
}
$ui.Lang.Add_Click({$script:de=!$script:de; Translate})
$ui.Search.Add_TextChanged({Refresh-List})
$ui.Filter.Add_SelectionChanged({Refresh-List})
$ui.All.Add_Click({foreach($box in Visible-Boxes){if($box.Config){$selected[$box.Email]=$box}}; Refresh-List})
$ui.None.Add_Click({$selected.Clear(); Refresh-List})
$ui.Mode.Add_SelectionChanged({
    $ui.Dates.IsEnabled=$ui.Mode.SelectedIndex -eq 0
    $ui.Compose.IsEnabled=$ui.Audience.IsEnabled=$ui.Mode.SelectedIndex -ne 2
})
foreach($name in 'Bold','Italic','Underline'){
    $ui[$name].Add_Click({
        $cmd='Toggle'+$this.Name
        [Windows.Documents.EditingCommands]::$cmd.Execute($null,(Editor))
    })
}
$ui.Clear.Add_Click({(Editor).Selection.ClearAllProperties()})
$ui.Undo.Add_Click({(Editor).Undo()})
$ui.Redo.Add_Click({(Editor).Redo()})
function Set-Ink($hex){
    if($hex -notmatch '^#?[0-9a-f]{6}$'){throw (L 'Bitte sechs Hex-Zeichen eingeben, z. B. #164D92.' 'Enter six hex digits, e.g. #164D92.')}
    $ui.Hex.Text='#'+$hex.TrimStart('#').ToUpperInvariant()
    $brush=[Windows.Media.BrushConverter]::new().ConvertFromString($ui.Hex.Text)
    $ui.Paint.Background=$brush
    $rgb=$brush.Color
    $ui.Paint.Foreground=if((299*$rgb.R+587*$rgb.G+114*$rgb.B) -gt 140000){'Black'}else{'White'}
    $ed=Editor
    $ed.Selection.ApplyPropertyValue([Windows.Documents.TextElement]::ForegroundProperty,$brush)
    [void]$ed.Focus()
}
$ui.Paint.Add_Click({Guard {Set-Ink $ui.Hex.Text}})
$ui.Hex.Add_KeyDown({if($_.Key -eq 'Enter'){$_.Handled=$true; Guard {Set-Ink $ui.Hex.Text}}})
$ui.Palette.Add_Click({Guard {
    Add-Type -AssemblyName System.Windows.Forms
    $picker=[Windows.Forms.ColorDialog]::new()
    try{
        $picker.FullOpen=$true
        $picker.Color=[Drawing.ColorTranslator]::FromHtml($ui.Paint.Background.Color.ToString().Remove(1,2))
        if($picker.ShowDialog() -eq 'OK'){Set-Ink ($picker.Color.ToArgb().ToString('X8').Substring(2))}
    }finally{$picker.Dispose()}
}})
foreach($name in 'Size','Token'){
    $ui[$name].Add_SelectionChanged({
        if($this.SelectedIndex -lt 1){return}
        $v=$this.SelectedItem.Content
        $ed=Editor
        switch($this.Name){
            Size {$ed.Selection.ApplyPropertyValue([Windows.Documents.TextElement]::FontSizeProperty,([double]$v*4/3))}
            Token {$ed.Selection.Text="{$v}"; $ed.CaretPosition=$ed.Selection.End}
        }
        $this.SelectedIndex=0
        [void]$ed.Focus()
    })
}
$ui.Link.Add_Click({Guard {
    $s=(Editor).Selection
    if($s.IsEmpty){throw (L 'Text markieren' 'Select text')}
    $url=[Microsoft.VisualBasic.Interaction]::InputBox('https://','Link')
    if(!$url){return}
    if($url -notmatch '^https?://' -or !([uri]$url).Host){throw 'HTTPS / HTTP'}
    $link=[Windows.Documents.Hyperlink]::new($s.Start,$s.End)
    $link.NavigateUri=$url
}})
function Pick($save,$ext){
    $dialog=if($save){[Microsoft.Win32.SaveFileDialog]::new()}else{[Microsoft.Win32.OpenFileDialog]::new()}
    $dialog.Filter="M365|*.$ext"
    if($dialog.ShowDialog($window)){$dialog.FileName}
}
function RangeOf($ed){[Windows.Documents.TextRange]::new($ed.Document.ContentStart,$ed.Document.ContentEnd)}
$ui.Save.Add_Click({Guard {
    $path=Pick $true 'reply'
    if($path){
        $lines=foreach($ed in $ui.Internal,$ui.External){
            $stream=[IO.MemoryStream]::new()
            (RangeOf $ed).Save($stream,'Rich Text Format')
            [Convert]::ToBase64String($stream.ToArray())
        }
        [IO.File]::WriteAllLines($path,[string[]]$lines)
    }
}})
$ui.Load.Add_Click({Guard {
    $path=Pick $false 'reply'
    if($path){
        $lines=[IO.File]::ReadAllLines($path)
        $i=0
        foreach($ed in $ui.Internal,$ui.External){
            (RangeOf $ed).Load([IO.MemoryStream]::new([Convert]::FromBase64String($lines[$i++])), 'Rich Text Format')
        }
    }
}})
function New-Plan {
    if(!$selected.Count){throw (L 'Postfach auswählen' 'Select a mailbox')}
    $cfg=@{AutoReplyState=@('Scheduled','Enabled','Disabled')[$ui.Mode.SelectedIndex]}
    $wallTimes=@{}
    if($cfg.AutoReplyState -eq 'Scheduled'){
        $cfg.StartTime=Read-Time $ui.Start.SelectedDate $ui.StartTime.Text $ui.Zone.Tag
        $cfg.EndTime=Read-Time $ui.End.SelectedDate $ui.EndTime.Text $ui.Zone.Tag
        $wallTimes=$cfg.Clone()
        $cfg.StartTime=Convert-LocalTime $wallTimes.StartTime $ui.Zone.Tag
        $cfg.EndTime=Convert-LocalTime $wallTimes.EndTime $ui.Zone.Tag
        if($cfg.EndTime -le $cfg.StartTime -or $cfg.EndTime -le (Get-Date)){throw (L 'Endzeit prüfen' 'Check end time')}
    }
    if($cfg.AutoReplyState -ne 'Disabled'){
        $cfg.ExternalAudience=@('All','Known','None')[$ui.Audience.SelectedIndex]
        foreach($n in 'Internal','External'){
            if($n -eq 'External' -and $cfg.ExternalAudience -eq 'None'){continue}
            if(!(RangeOf $ui[$n]).Text.Trim()){throw "$n / "+(L 'Text fehlt' 'Missing text')}
            $cfg[$n+'Message']=Convert-Reply $ui[$n].Document.Blocks
        }
    }
    foreach($box in $selected.Values | Sort-Object Email){
        $next=$cfg.Clone()
        foreach($k in 'InternalMessage','ExternalMessage'){
            if($cfg[$k]){$next[$k]=Expand-Reply $cfg[$k] $box $wallTimes}
        }
        [pscustomobject]@{Email=$box.Email; Before=$box.Config; Next=$next}
    }
}

. "$PSScriptRoot/Actions.ps1"
Translate
if(!$Test){
    $ui.Internal.AppendText((L "Wir sind ab {ReturnDate} wieder erreichbar.`nViele Grüße`n{DisplayName}" "We will be back on {ReturnDate}.`nBest regards`n{DisplayName}"))
    $ui.External.AppendText((L "Vielen Dank für Ihre Nachricht.`nWir sind ab {ReturnDate} wieder für Sie da.`n`nFreundliche Grüße`n{DisplayName}" "Thank you for your message.`nWe will be back on {ReturnDate}.`n`nBest regards`n{DisplayName}"))
    try{[void]$window.ShowDialog()}finally{if($live){Exchange Close}; $worker.Dispose()}
}

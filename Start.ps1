param([switch]$Test)
$ErrorActionPreference='Stop'
Add-Type -AssemblyName PresentationFramework,Microsoft.VisualBasic
. "$PSScriptRoot/Core.ps1"
[xml]$xml=Get-Content "$PSScriptRoot/Main.xaml" -Raw
$window=[Windows.Markup.XamlReader]::Load([Xml.XmlNodeReader]::new($xml))
$work=[Windows.SystemParameters]::WorkArea
$window.MinHeight=[Math]::Min($window.MinHeight,$work.Height)
$window.MinWidth=[Math]::Min($window.MinWidth,$work.Width)
$window.Height=[Math]::Min($window.Height,$work.Height)
$window.Width=[Math]::Min($window.Width,$work.Width)
$ui=@{}
foreach($node in $xml.SelectNodes('//*[@Name]')){$ui[$node.Name]=$window.FindName($node.Name)}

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
function Editor {$ui.Tabs.SelectedItem.Content}
function Update-Count {
    $ui.Responses.Text=L 'Automatic reply'
    if($selected.Count -gt 1){$ui.Responses.Text=(L 'Shared draft · {0} mailboxes') -f $selected.Count}
    $ui.Count.Text="$($selected.Count) / $($data.Count) "+(L 'selected')}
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
            Disabled {L 'Off'}
            Enabled {L 'On'}
            Scheduled {if(Test-Protected $box.Config){L 'Scheduled'}else{L 'Expired'}}
            default {'?'}
        }
        $cb.Content="$($box.DisplayName) · $state`n$($box.Email)"
        $hint=$box.Email
        if($box.Config.AutoReplyState -eq 'Scheduled'){
            $hint+="`n{0:g} – {1:g}" -f $box.Config.StartTime,$box.Config.EndTime
        }
        if($box.Config.AutoReplyState -in 'Scheduled','Enabled'){
            $cb.ToolTip='…'
            $cb.Add_ToolTipOpening({
                $this.ToolTip=New-ReplyHint $this.Tag
            })
            [Windows.Controls.ToolTipService]::SetShowDuration($cb,20000)
        }else{$cb.ToolTip=$hint}
        $cb.Add_Click({
            if($this.IsChecked){$selected[$this.Tag.Email]=$this.Tag}else{$selected.Remove($this.Tag.Email)}
            Update-Count
        })
        [void]$ui.Rows.Children.Add($cb)
    }
    if(!$ui.Rows.Children.Count){[void]$ui.Rows.Children.Add((L 'No matches'))}
    Update-Count
}
function Plain($html){[Net.WebUtility]::HtmlDecode(($html -replace '(?i)<br[^>]*>|</p>',"`n" -replace '<[^>]*>',''))}
function Translate {
    $ui.Existing.Content=L 'Existing replies'
    $ui.Folder.ToolTip=L 'Open personal templates'
    Update-Templates
    $ui.Zone.ToolTip=L 'Choose time zone'
    $ui.Grip.ToolTip=L 'Drag to resize editor'
    $ui.Palette.Content=L 'Color …'
    $ui.Paint.ToolTip=L 'Apply hex color'
    $ui.TitleText.Text=L 'Automatic replies'
    $ui.FindLabel.Text=$ui.Search.ToolTip=L 'Find name or email'
    $ui.Backup.ToolTip=L 'Unencrypted .oof file for later restore'
    $ui.Connect.Content=if($live){L 'Disconnect'}else{L 'Connect'}
    foreach($pair in @('Boxes|Mailboxes','Period|Schedule','StartLabel|Start','EndLabel|End','Responses|Automatic reply','All|All visible','None|Clear all','Preview|Preview','Apply|Review and apply','Save|Save template','Load|Load template','Backup|Back up previous replies and schedules','Restore|Restore','Clear|Clear style','Link|Link','InternalTab|Internal','ExternalTab|External')){
        $n,$e=$pair.Split('|')
        $c=$ui[$n]
        $prop=if($c -is [Windows.Controls.TextBlock]){'Text'}elseif($n.EndsWith('Tab')){'Header'}else{'Content'}
        $c.$prop=L $e
    }
    foreach($line in 'Filter|All types;User;Shared','Mode|Scheduled;Always on;Disable','Audience|External · All;External · Contacts;Internal only'){
        $n,$e=$line.Split('|')
        $labels=$e.Split(';')
        foreach($i in 0..2){$ui[$n].Items[$i].Content=L $labels[$i]}
    }
    Refresh-List
}
function Guard([scriptblock]$action){
    try{& $action}catch{[void][Windows.MessageBox]::Show($window,$_.Exception.Message,'M365','OK','Warning')}
}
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
    if($hex -notmatch '^#?[0-9a-f]{6}$'){throw (L 'Enter six hex digits, e.g. #164D92.')}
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
    if($s.IsEmpty){throw (L 'Select text')}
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
$templateRoot=Join-Path $PSScriptRoot 'own_templates'
if($Test){
    $templateRoot=Join-Path $env:TEMP ('OOF-'+[guid]::NewGuid())
}
function Update-Templates {
    $old=$ui.Templates.SelectedItem.Tag
    $ui.Templates.Items.Clear()
    $code=$ui.Lang.SelectedItem.Tag.Code.Split('-')[0]
    if($code -notin 'de','en'){$code='en'}
    $defaults=Join-Path $PSScriptRoot "Templates\$code"
    foreach($base in $defaults,$templateRoot){
        foreach($folder in Get-ChildItem -LiteralPath $base -Directory -ErrorAction Ignore | Sort-Object Name){
            if($folder.Attributes -band [IO.FileAttributes]::ReparsePoint){continue}
            $entry=[Windows.Controls.ComboBoxItem]::new()
            $entry.Tag=$folder.FullName
            $entry.Content=if($base -eq $defaults){"★ $($folder.Name)"}else{$folder.Name}
            $entry.ToolTip=$folder.FullName
            [void]$ui.Templates.Items.Add($entry)
            if($entry.Tag -eq $old){$ui.Templates.SelectedItem=$entry}
        }
    }
    if($ui.Templates.SelectedIndex -lt 0){$ui.Templates.SelectedIndex=0}
}
function Read-Template($path){
    $file=Get-Item -LiteralPath $path
    if($file.Length -gt 524288 -or $file.Attributes -band [IO.FileAttributes]::ReparsePoint){throw $file.Name}
    $xml=[xml]::new()
    $xml.PreserveWhitespace=$true
    $xml.XmlResolver=$null
    $settings=[Xml.XmlReaderSettings]::new()
    $settings.DtdProcessing='Prohibit'
    $reader=[Xml.XmlReader]::Create([IO.StringReader]::new([IO.File]::ReadAllText($path)), $settings)
    try{$xml.Load($reader)}finally{$reader.Dispose()}
    $body=$xml.SelectSingleNode('/html/body')
    if(!$body -or $xml.SelectNodes('/html/*').Count -ne 1 -or $xml.SelectNodes('//*').Count -gt 5000){throw (L 'Unsupported template HTML')}
    $paragraph=[Windows.Documents.Paragraph]::new()
    Add-PreviewNodes $paragraph $body 0
    $paragraph
}
function Import-Template($dir){
    $external=Read-Template (Join-Path $dir 'external.html')
    $internal=Read-Template (Join-Path $dir 'internal.html')
    foreach($editor in $ui.External,$ui.Internal){
        $editor.Document.Blocks.Clear()
        if($editor.Name -eq 'External'){$editor.Document.Blocks.Add($external)}
        else{$editor.Document.Blocks.Add($internal)}
        $editor.Tag='edited'
    }
}
function Save-Template($name){
    if(!$name -or $name.Length -gt 80 -or $name -match '[. ]$|^(con|prn|aux|nul|com\d|lpt\d)(\.|$)' -or $name.IndexOfAny([IO.Path]::GetInvalidFileNameChars()) -ge 0){throw (L 'Invalid template name')}
    $dir=Join-Path $templateRoot $name
    if(Test-Path -LiteralPath $dir){throw (L 'Choose a new template name')}
    $external=Convert-Reply $ui.External.Document.Blocks
    $internal=Convert-Reply $ui.Internal.Document.Blocks
    $null=[IO.Directory]::CreateDirectory($templateRoot)
    $tmp=Join-Path $templateRoot ('.'+[guid]::NewGuid())
    $null=[IO.Directory]::CreateDirectory($tmp)
    try{
        [IO.File]::WriteAllText((Join-Path $tmp 'external.html'),$external)
        [IO.File]::WriteAllText((Join-Path $tmp 'internal.html'),$internal)
        [IO.Directory]::Move($tmp,$dir)
    }finally{
        if([IO.Directory]::Exists($tmp)){
            foreach($f in 'external.html','internal.html'){[IO.File]::Delete((Join-Path $tmp $f))}
            [IO.Directory]::Delete($tmp)
        }
    }
    Update-Templates
    $ui.Templates.SelectedItem=$ui.Templates.Items | Where-Object Tag -eq $dir
}
$ui.Folder.Add_Click({Guard {
    $null=[IO.Directory]::CreateDirectory($templateRoot)
    Invoke-Item -LiteralPath $templateRoot
}})
$ui.Save.Add_Click({Guard {
    $name=[Microsoft.VisualBasic.Interaction]::InputBox((L 'Template name'),$ui.Save.Content).Trim()
    if($name){Save-Template $name}
}})
$ui.Load.Add_Click({Guard {
    if(!$ui.Templates.SelectedItem){return}
    if($ui.External.Tag -eq 'edited' -or $ui.Internal.Tag -eq 'edited'){
        if([Windows.MessageBox]::Show($window,(L 'Replace both drafts?'),$ui.Load.Content,'YesNo','Question','No') -ne 'Yes'){return}
    }
    Import-Template $ui.Templates.SelectedItem.Tag
}})
function New-Plan {
    if(!$selected.Count){throw (L 'Select a mailbox')}
    $cfg=@{AutoReplyState=@('Scheduled','Enabled','Disabled')[$ui.Mode.SelectedIndex]}
    $wallTimes=@{}
    if($cfg.AutoReplyState -eq 'Scheduled'){
        $cfg.StartTime=Read-Time $ui.Start.SelectedDate $ui.StartTime.Text $ui.Zone.Tag
        $cfg.EndTime=Read-Time $ui.End.SelectedDate $ui.EndTime.Text $ui.Zone.Tag
        $wallTimes=$cfg.Clone()
        $cfg.StartTime=Convert-LocalTime $wallTimes.StartTime $ui.Zone.Tag
        $cfg.EndTime=Convert-LocalTime $wallTimes.EndTime $ui.Zone.Tag
        if($cfg.EndTime -le $cfg.StartTime -or $cfg.EndTime -le (Get-Date)){throw (L 'Check end time')}
    }
    if($cfg.AutoReplyState -ne 'Disabled'){
        $cfg.ExternalAudience=@('All','Known','None')[$ui.Audience.SelectedIndex]
        foreach($n in 'Internal','External'){
            if($n -eq 'External' -and $cfg.ExternalAudience -eq 'None'){continue}
            if(!(RangeOf $ui[$n]).Text.Trim()){throw "$n / "+(L 'Missing text')}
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
. "$PSScriptRoot/Language.ps1"
Initialize-Language
if(!$Test){
    try{[void]$window.ShowDialog()}finally{if($live){Exchange Close}; $worker.Dispose()}
}

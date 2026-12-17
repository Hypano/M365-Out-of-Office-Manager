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
$states='All statuses','On','Scheduled','Off','Expired','Loading','Unavailable'
$colors='Gray','SeaGreen','RoyalBlue','SlateGray','DarkOrange','DarkCyan','Crimson'
function State-Index($box){
    if($box.Loading){return 5}
    switch($box.Config.AutoReplyState){
        Enabled {1}
        Scheduled {
            if(!(Test-Protected $box.Config)){4}
            elseif($box.Config.StartTime -le (Get-Date)){1}
            else{2}
        }
        Disabled {3}
        default {6}
    }
}
function Visible-Boxes {
    $q=$ui.Search.Text
    $data | Where-Object {($ui.StateFilter.SelectedIndex -le 0 -or (State-Index $_) -eq $ui.StateFilter.SelectedIndex) -and (!$ui.Filter.SelectedIndex -or $_.Type -eq $ui.Filter.SelectedIndex) -and "$($_.DisplayName) $($_.Email)" -match [regex]::Escape($q)}
}
function New-MailboxRow($box){
        $cb=[Windows.Controls.CheckBox]::new()
        $cb.Margin='4,9'
        $cb.Tag=$box
        $cb.IsEnabled=$null -ne $box.Config
        $cb.IsChecked=$selected.ContainsKey($box.Email)
        $index=State-Index $box
        $label=[Windows.Controls.TextBlock]::new()
        $label.Width=202
        $label.TextTrimming='CharacterEllipsis'
        $label.Inlines.Add([Windows.Documents.Run]::new($box.DisplayName+"`n"))
        $badge=[Windows.Documents.Run]::new("● "+(L $states[$index])+"  ")
        $badge.Foreground=$colors[$index]
        $badge.FontSize=12
        $label.Inlines.Add($badge)
        $address=[Windows.Documents.Run]::new($box.Email)
        $address.FontSize=12
        $label.Inlines.Add($address)
        $cb.Content=$label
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
        $cb
}
$rowLookup=@{}
function Refresh-List {
    $rowLookup.Clear()
    $ui.Rows.Children.Clear()
    foreach($box in Visible-Boxes){
        $rowLookup[$box.Email]=$ui.Rows.Children.Add((New-MailboxRow $box))
    }
    if(!$ui.Rows.Children.Count){[void]$ui.Rows.Children.Add((L 'No matches'))}
    Update-Count
}
function Plain($html){[Net.WebUtility]::HtmlDecode(($html -replace '(?i)<br[^>]*>|</p>',"`n" -replace '<[^>]*>',''))}
function Translate {
    $ui.TemplateHint.Text=L 'Choose template'
    $ui.Manage.ToolTip=L 'Manage templates'
    $ui.Source.ToolTip=L 'Edit HTML'
    $idx=[Math]::Max(0,$ui.StateFilter.SelectedIndex)
    $ui.StateFilter.Items.Clear()
    foreach($key in $states){[void]$ui.StateFilter.Items.Add((L $key))}
    $ui.StateFilter.SelectedIndex=$idx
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
    foreach($pair in @('Boxes|Mailboxes','Period|Schedule','StartLabel|Start','EndLabel|End','Responses|Automatic reply','All|All visible','None|Clear all','Preview|Preview','Apply|Review and apply','Save|Save template','NewTemplate|New template','Backup|Back up previous replies and schedules','Restore|Restore','Clear|Clear style','Link|Link','InternalTab|Internal','ExternalTab|External')){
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
function Guard([scriptblock]$operationBlock){
    try{& $operationBlock}catch{[void][Windows.MessageBox]::Show($window,$_.Exception.Message,'M365','OK','Warning')}
}
$ui.Search.Add_TextChanged({Refresh-List})
$ui.StateFilter.Add_SelectionChanged({Refresh-List})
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
. "$PSScriptRoot/Templates.ps1"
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
            $cfg[$n+'Message']=Get-DraftHtml $ui[$n]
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

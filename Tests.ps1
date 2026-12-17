$ErrorActionPreference='Stop'
. "$PSScriptRoot/App/Start.ps1" -Test
. "$PSScriptRoot/App/Exchange.ps1"
function Check($ok,$label){if(!$ok){throw $label}}
function Click-Control($ctrl){$ctrl.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))}
function Expect-Failure($action){
    try{& $action}catch{return}
    throw 'Expected failure'
}
foreach($width in 800,1130){
    $window.Width=$width
    $window.Measure([Windows.Size]::new($width,650))
    $window.Arrange([Windows.Rect]::new(0,0,$width,650))
    $window.UpdateLayout()
}
Check ($window.Height -le [Windows.SystemParameters]::WorkArea.Height) 'Fit available height'
Check ((Editor) -eq $ui.External) 'External tab on startup'
Check ($ui.Tabs.SelectedIndex -eq 0) 'External first'
$ui.Tabs.SelectedIndex=1
Check ((Editor) -eq $ui.Internal) 'Internal second'
& {
    $script:installed=$false
    $script:approved=$false
    function Get-Module {if($script:installed){'ExchangeOnlineManagement'}}
    function Confirm-Installation {$script:approved}
    function Exchange($operation){Check ($operation -eq 'Install') 'Install only'; $script:installed=$true}
    Check (!(Ensure-Module) -and !$script:installed) 'Cancel installation'
    $script:approved=$true
    Check ((Ensure-Module) -and $script:installed) 'Install after confirmation'
    $script:approved=$false
    Check (Ensure-Module) 'Existing module'
}
Check ($ui.Start.SelectedDate -eq [datetime]::Today.AddDays(1)) 'Tomorrow'
Check ($ui.End.SelectedDate -eq $ui.Start.SelectedDate.AddDays(7)) 'Seven days'
function Select-Locale($code){$ui.Lang.SelectedItem=$ui.Lang.Items | Where-Object {$_.Tag.Code -eq $code}}
Select-Locale 'de'
Check ((RangeOf $ui.External).Text.Contains('Vielen Dank')) 'German default'
Select-Locale 'en'
Check ((RangeOf $ui.External).Text.Contains('Thank you')) 'English default'
$ui.Internal.AppendText('custom')
Select-Locale 'de'
Check ((RangeOf $ui.Internal).Text.Contains('custom')) 'Keep manual edits'
Check ((RangeOf $ui.External).Text.Contains('Vielen Dank')) 'Update untouched tab'
$ui.External.SelectAll()
$ui.External.Selection.ApplyPropertyValue([Windows.Documents.TextElement]::FontWeightProperty,[Windows.FontWeights]::Bold)
Select-Locale 'en'
Check ((RangeOf $ui.External).Text.Contains('Vielen Dank')) 'Preserve formatted draft'
Check ((Expand-Reply '{Domain} {FullDomain}' @{Email='info@uk.example.org'} @{}) -eq 'uk.example uk.example.org') 'Domain'
foreach($suffix in 'de','com','net'){
    Check ((Expand-Reply '{Domain}' @{Email="info@example.$suffix"} @{}) -eq 'example') 'Strip suffix'
}
$line=[Windows.Documents.Paragraph]::new()
Add-PreviewNodes $line ([xml]'<body><u>Label</u></body>').body
Check ((Convert-Inlines $line.Inlines) -match '<u>Label</u>') 'Underline'
Expect-Failure {Expand-Reply '{Domain}' @{Email='broken'} @{}}
foreach($lang in 'de','en'){
    Select-Locale $lang
    Check ($ui.Templates.Items.Count -eq 3) 'Default templates'
    foreach($entry in $ui.Templates.Items){
        Import-Template $entry.Tag
        foreach($ed in $ui.External,$ui.Internal){
            $rendered=Expand-Reply (Convert-Reply $ed.Document.Blocks) $data[0] @{EndTime=[datetime]::Today}
            Check ($rendered -match 'Alex River</strong>.*<br />.*example</span>') 'Template signature'
        }
    }
}
Save-Template 'Example'
$dir=$ui.Templates.SelectedItem.Tag
Check ($dir -eq (Join-Path $templateRoot 'Example')) 'Save and select'
Expect-Failure {Save-Template 'Example'}
Expect-Failure {Save-Template '..\escape'}
$ui.External.Document.Blocks.Clear()
Import-Template $dir
Check ((RangeOf $ui.External).Text.Contains('{Domain}')) 'Reload token'
$ui.External.AppendText('LOCAL')
[IO.File]::WriteAllText((Join-Path $dir 'internal.html'),'<html><body><script>bad</script></body></html>')
Expect-Failure {Import-Template $dir}
Check ((RangeOf $ui.External).Text.Contains('LOCAL')) 'Failed load preserves drafts'
$builtIn=$ui.Templates.Items[0].Tag
Expect-Failure {Manage-Template 'Delete' $builtIn}
Manage-Template 'Duplicate' $builtIn 'Clone'
$clone=$ui.Templates.SelectedItem.Tag
Manage-Template 'Set default' $clone
Manage-Template 'Rename' $clone 'Renamed'
$renamed=$ui.Templates.SelectedItem.Tag
Check ((Split-Path $renamed -Leaf) -eq 'Renamed') 'Rename'
Set-TemplateSelection $null
$ui.External.Tag=$ui.Internal.Tag='default'
Select-Default
Check ($ui.Templates.SelectedItem.Tag -eq $renamed) 'Startup template'
Manage-Template 'Delete' $renamed
Check (!(Test-Path $renamed) -and !(Test-Path (Default-File))) 'Trash and reset'
$signature='<html><body><p>{DisplayName}</p><table><tr><td><a href="mailto:{Email}">{Email}</a></td><td><img width="80" alt="Logo" src="https://example.com/logo.png" /></td></tr></table></body></html>'
Set-Draft $ui.External (Convert-TemplateHtml $signature)
Check ($ui.External.IsReadOnly -and (Get-DraftHtml $ui.External) -eq $signature) 'Preserve advanced HTML'
Save-Template 'HTML'
Import-Template $ui.Templates.SelectedItem.Tag
Check ((Get-DraftHtml $ui.External) -eq $signature) 'HTML roundtrip'
Expect-Failure {Convert-TemplateHtml '<img src="file:///C:/test" />'}
Expect-Failure {Convert-TemplateHtml '<span onclick="run()">Click</span>'}
Expect-Failure {Convert-TemplateHtml '<a href="javascript:alert(1)">test</a>'}
Import-Template $builtIn
$ui.StateFilter.SelectedIndex=3
Check ($ui.Rows.Children.Count -eq 5) 'Off filter'
$ui.StateFilter.SelectedIndex=0
$ui.External.Document.Blocks.Clear()
$ui.Internal.Document.Blocks.Clear()
$ui.Filter.SelectedIndex=2
Check ($ui.Rows.Children.Count -eq 4) 'Shared'
$ui.Search.Text='support'
Click-Control $ui.All
Check ($selected.Count -eq 1) 'Search'
$ui.Internal.AppendText('{FirstName}')
$ui.External.AppendText('Hello <&>')
Expect-Failure {New-Plan}
$ui.Internal.Document.Blocks.Clear()
$ui.Internal.AppendText('{DisplayName} {ReturnDate}')
$ui.Internal.SelectAll()
Click-Control $ui.Bold
$ui.Size.SelectedIndex=4
$ui.Hex.Text='#dc143c'
Click-Control $ui.Paint
Expect-Failure {Set-Ink 'ZZZZZZ'}
$p=New-Plan
$p.Next.InternalMessage
Check ($p.Next.InternalMessage -match '<strong>Support' -and $p.Next.InternalMessage -match 'DC143C' -and $p.Next.InternalMessage -match '14pt') 'HTML'
Check ($p.Next.ExternalMessage -match '&lt;&amp;&gt;') 'Escape'
Expect-Failure {Read-Time (Get-Date) '25:11'}
$ui.End.SelectedDate=[datetime]::Today
Expect-Failure {New-Plan}
$ui.End.SelectedDate=[datetime]::Today.AddDays(8)
$ui.Search.Clear()
$ui.Filter.SelectedIndex=0
Click-Control $ui.All
$plan=@(New-Plan)
Check ($plan.Count -eq 10) 'All'
$sample=[Windows.Documents.FlowDocument]::new()
$para=[Windows.Documents.Paragraph]::new([Windows.Documents.Run]::new("A`r`nB"))
$para.Inlines.Add([Windows.Documents.LineBreak]::new())
$para.Inlines.Add([Windows.Documents.Run]::new('C'))
$sample.Blocks.Add($para)
$sample.Blocks.Add([Windows.Documents.Paragraph]::new())
$sample.Blocks.Add([Windows.Documents.Paragraph]::new([Windows.Documents.Run]::new('D')))
$html=Convert-Reply $sample.Blocks
Check ($html.StartsWith('<html><body>') -and ([regex]::Matches($html,'<br />')).Count -eq 4) 'Newlines'
$panel=[Windows.Controls.DockPanel]::new()
Show-ReplyPreview $panel $plan
$reader=$panel.Children[2]
Check ($reader.Document.Blocks.LastBlock.Inlines.FirstInline.Foreground.Color.ToString() -eq '#FFDC143C') 'Preview ink'
$panel.Children[0].SelectedIndex=1
Check ((RangeOf $reader).Text.Contains(($data | Where-Object Email -eq $plan[1].Email).DisplayName)) 'Preview switch'
$panel.Children[1].IsChecked=$true
Click-Control $panel.Children[1]
Check ((RangeOf $reader).Text.Contains($plan[1].Next.InternalMessage)) 'HTML source'
$previewPara=[Windows.Documents.Paragraph]::new()
Add-PreviewNodes $previewPara ([xml]$html).html.body
Check (([Windows.Documents.TextRange]::new($previewPara.ContentStart,$previewPara.ContentEnd).Text -replace '\r','') -eq "A`nB`nC`n`nD") 'Preview breaks'
$window.Show()
foreach($size in @(@(790,540),@(920,660),@(1130,810))){
    $window.Width=$size[0]
    $window.Height=$size[1]
    $window.UpdateLayout()
    foreach($ctrl in $ui.Backup,$ui.Restore){
        $corner=$ctrl.TranslatePoint([Windows.Point]::new($ctrl.ActualWidth,$ctrl.ActualHeight),$window.Content)
        Check ($ctrl.ActualHeight -gt 0 -and $corner.Y -le $window.Content.ActualHeight -and $corner.X -le $window.Content.ActualWidth) 'Backup controls fit'
    }
}
$window.UpdateLayout()
$ui.Tabs.SelectedIndex=0
$ui.External.AppendText("`nSecond`n`nFourth")
$window.UpdateLayout()
$lines=@($ui.External.Document.Blocks | ForEach-Object {$_.ContentStart.GetCharacterRect('Forward').Y})
Check ($lines.Count -eq 4 -and ($lines[1]-$lines[0]) -gt 10 -and ($lines[1]-$lines[0]) -lt 26) 'Compact Enter'
$drag=[Windows.Controls.Primitives.DragDeltaEventArgs]::new(0,55)
$drag.RoutedEvent=[Windows.Controls.Primitives.Thumb]::DragDeltaEvent
$ui.Grip.RaiseEvent($drag)
Check ($ui.External.Height -eq 225 -and $ui.Internal.Height -eq 225) 'Resize both tabs'
$berlin=[TimeZoneInfo]::FindSystemTimeZoneById('W. Europe Standard Time')
Expect-Failure {Read-Time ([datetime]::new(2026,3,29)) '02:30' $berlin}
Expect-Failure {Read-Time ([datetime]::new(2026,10,25)) '02:30' $berlin}
$summer=Convert-LocalTime ([datetime]::new(2026,7,1,1,30,0)) $berlin
Check ($summer.ToUniversalTime() -eq [datetime]::new(2026,6,30,23,30,0)) 'Summer offset'
$ui.Tabs.SelectedIndex=0
$sourceTimer=[Windows.Threading.DispatcherTimer]::new()
$sourceTimer.Interval=[timespan]::FromMilliseconds(150)
$sourceTimer.Add_Tick({
    $sourceTimer.Stop()
    $modal=$window.OwnedWindows[0]
    $modal.Content.Children[1].Text='<p>{Domain}</p><img src="https://example.com/image.png" alt="Logo">'
    Click-Control $modal.Content.Children[0].Children[0]
})
$sourceTimer.Start()
Click-Control $ui.Source
Check ($ui.External.IsReadOnly -and !$ui.FormatBar.IsEnabled) 'Source mode'
$resolved=@(New-Plan)[0].Next.ExternalMessage
Check ($resolved -match '<p>example</p>' -and $resolved -match 'image.png') 'HTML plan'
$zoneTimer=[Windows.Threading.DispatcherTimer]::new()
$zoneTimer.Interval=[timespan]::FromMilliseconds(150)
$zoneTimer.Add_Tick({
    $zoneTimer.Stop()
    $pickerWindow=$window.OwnedWindows[0]
    $pickerWindow.Content.Children[1].SelectedValue='UTC'
    Click-Control $pickerWindow.Content.Children[0]
})
$zoneTimer.Start()
Click-Control $ui.Zone
Check ($ui.Zone.Tag.Id -eq 'UTC') 'Zone picker'
Set-Zone ([TimeZoneInfo]::Local)
Check ($ui.StateFilter.TranslatePoint([Windows.Point]::new(0,0),$window).Y -eq $ui.Filter.TranslatePoint([Windows.Point]::new(0,0),$window).Y) 'Filters aligned'
$office=Convert-TemplateHtml '<html><head><meta charset="utf-8"></head><body>Hi<br>Team</body></html>'
Check ($office.Html -eq '<html><body>Hi<br />Team</body></html>') 'Skip HTML metadata'
$mail=@"
<html lang="en"><head><meta charset="utf-8"></head><body style="font-family:Calibri,Arial,sans-serif;font-size:12pt;line-height:1.4">
<p style="margin:0 0 16px"><strong style="color:#124578">{ReturnDate}</strong><br>{DisplayName}</p>
<div style="font-size:10.5pt;border-top:1px solid #cccccc"><img src="https://example.com/image.png?a=1&b=2" alt="Logo" style="alignment-baseline:middle;border:0;display:inline-block;vertical-align:middle;height:16px;width:66.6667px;max-width:100px;" width="66.6667" height="16"><a href="tel:+123" style="color:inherit;white-space:nowrap">Call</a></div>
</body></html>
"@
$parsed=Convert-TemplateHtml $mail
Check ($parsed.Advanced -and $parsed.Html.Contains('font-family:Calibri') -and $parsed.Html.Contains('white-space:nowrap')) 'Email styles retained'
Check ($parsed.Html.Contains('a=1&amp;b=2') -and (Convert-TemplateHtml $parsed.Html).Html -ceq $parsed.Html) 'Stable HTML on reimport'
Check ($parsed.Paragraph.FontSize -eq 16 -and $parsed.Paragraph.Inlines.FirstInline.NextInline.Inlines.FirstInline.Foreground.Color.ToString() -eq '#FF124578') 'Preview inherits email styles'
Expect-Failure {Convert-TemplateHtml '<html><body style="background-color:url(https://example.com)">No</body></html>'}
Expect-Failure {Convert-TemplateHtml '<img src="https://example.com/logo.png" onerror="bad()">'}
& {
    function Request-TemplateName($operation){'Menu copy'}
    function Confirm-ReplaceDrafts {$true}
    $ui.Templates.SelectedIndex=1
    Check ((RangeOf $ui.External).Text.Contains('Our office') -and (RangeOf $ui.Internal).Text.Contains('reopens')) 'Load both on selection'
    $ui.External.AppendText(' draft')
    & {
        function Confirm-ReplaceDrafts {$false}
        $ui.Templates.SelectedIndex=2
        Check ($ui.Templates.SelectedIndex -eq 1 -and (RangeOf $ui.External).Text.Contains(' draft')) 'Cancel switch'
        Click-Control $ui.NewTemplate
        Check ((RangeOf $ui.External).Text.Contains(' draft')) 'Cancel new'
    }
    Click-Control $ui.NewTemplate
    Check (!$ui.External.IsReadOnly -and !(RangeOf $ui.External).Text.Trim() -and !(RangeOf $ui.Internal).Text.Trim() -and $ui.Templates.SelectedIndex -eq -1) 'Blank template'
    $ui.Templates.SelectedIndex=0
    $ui.External.AppendText('discard on duplicate')
    Click-Control $ui.Manage
    $menu=$ui.Manage.Tag
    $menu.Items[0].RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.MenuItem]::ClickEvent))
    $menu.IsOpen=$false
    Check (!(RangeOf $ui.External).Text.Contains('discard on duplicate') -and (RangeOf $ui.External).Text.Contains('out of the office')) 'Duplicate loads saved content'
    Check ($ui.Templates.SelectedItem.Content -eq 'Menu copy') 'Duplicate via menu'
    Check (Test-Path -LiteralPath (Join-Path $templateRoot 'Menu copy/external.html')) 'Copied file'
}
$hint=New-ReplyHint ([pscustomobject]@{Email='demo@example.com';Config=$p.Next})
Check ($hint.Children[4].Inlines.FirstInline.FontWeight -eq 'Bold') 'Tooltip bold'
Check ($hint.Children[4].Inlines.FirstInline.Foreground.Color.ToString() -eq '#FFDC143C') 'Tooltip color'
Check (((Format-StoredReply '<style>css</style><div>A<br>B</div>').Inlines.Text -join '') -eq "A`nB") 'Existing HTML'
$timer=[Windows.Threading.DispatcherTimer]::new()
$timer.Interval=[timespan]::FromMilliseconds(150)
$timer.Add_Tick({
    $timer.Stop()
    $modal=$window.OwnedWindows[0]
    $script:summary=$modal.Content.Children[2].Text
    Click-Control $modal.Content.Children[0]
})
$timer.Start()
$ui.Backup.IsChecked=$true
$file=Join-Path $env:TEMP ("demo-"+[guid]::NewGuid()+".oof")
function Pick {$file}
Apply-Plan $plan $false
$ui.Status.Text
Check (@($data | Where-Object {$_.Config.InternalMessage -match '<strong>'}).Count -eq 5) 'Protection'
Check ($summary -match 'example.com') 'Review'
Check ((Import-Clixml $file).Rows.Count -eq 5) 'Backup'
$ui.Backup.IsChecked=$false
function Review { $true }
Click-Control $ui.Restore
Check (@($data | Where-Object {$_.Config.InternalMessage -match '<strong>'}).Count -eq 0) 'Restore'
Remove-Item -LiteralPath $file
$window.Close()
function Get-MailboxAutoReplyConfiguration { $script:mock }
function Set-MailboxAutoReplyConfiguration {param($Identity,$AutoReplyState,$InternalMessage); $script:writes++}
$mock=$plan[0].Before.Clone()
$writes=0
$null=Write-Reply $plan[0]
Check ($writes -eq 1) 'Write'
$mock.InternalMessage='changed'
Expect-Failure {Write-Reply $plan[0]}
Check ($writes -eq 1) 'Conflict'
Exchange Close
$worker.Commands.Clear()
[void]$worker.AddScript({
    function global:Get-MailboxAutoReplyConfiguration {
        param($Identity)
        if($Identity -eq 'sales@example.com'){throw 'Unavailable'}
        @{AutoReplyState='Enabled'}
    }
    function global:Get-User { @{FirstName='Alex'} }
})
$null=$worker.Invoke()
$data=@(New-Demo)
foreach($item in $data){
    $item.Config=$null
    $item | Add-Member NoteProperty Loading $true
}
Start-Details
Check (!$ui.Apply.IsEnabled -and $ui.Search.IsEnabled) 'Inventory stays interactive'
Check ($loadJob.AsyncWaitHandle.WaitOne(5000)) 'Background completion'
Receive-Details
Check ($ui.Apply.IsEnabled -and !$busy -and $ui.Progress.Value -eq 10) 'Progress completion'
Check ($data[0].Config.AutoReplyState -eq 'Enabled' -and !$data[9].Config -and !$data[9].Loading) 'Partial result'

$worker.Dispose()
'PASS'

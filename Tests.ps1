$ErrorActionPreference='Stop'
. "$PSScriptRoot/Start.ps1" -Test
. "$PSScriptRoot/Exchange.ps1"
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
Click-Control $ui.Lang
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
$worker.Dispose()
'PASS'

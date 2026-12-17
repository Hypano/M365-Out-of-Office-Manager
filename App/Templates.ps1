$baseDir=Split-Path $PSScriptRoot
$templateRoot=Join-Path $baseDir 'Templates_own'
if($Test){
    $templateRoot=Join-Path $env:TEMP ('OOF-'+[guid]::NewGuid())
}
$syncTemplates=$false
function Set-TemplateSelection($item){
    $script:syncTemplates=$true
    try{$ui.Templates.SelectedItem=$item}
    finally{$script:syncTemplates=$false}
}
function Confirm-ReplaceDrafts {
    if($ui.External.Tag -ne 'edited' -and $ui.Internal.Tag -ne 'edited'){return $true}
    [Windows.MessageBox]::Show($window,(L 'Replace both drafts?'),$ui.NewTemplate.Content,'YesNo','Question','No') -eq 'Yes'
}
function Update-Templates {
    $old=$ui.Templates.SelectedItem.Tag
    $ui.Templates.Items.Clear()
    $code=$ui.Lang.SelectedItem.Tag.Code.Split('-')[0]
    if($code -notin 'de','en'){$code='en'}
    $defaults=Join-Path $baseDir "Templates\$code"
    foreach($base in $defaults,$templateRoot){
        foreach($folder in Get-ChildItem -LiteralPath $base -Directory -ErrorAction Ignore | Sort-Object Name){
            if($folder.Name.StartsWith('.') -or $folder.Attributes -band [IO.FileAttributes]::ReparsePoint){continue}
            $entry=[Windows.Controls.ComboBoxItem]::new()
            $entry.Tag=$folder.FullName
            $entry.Content=if($base -eq $defaults){"★ $($folder.Name)"}else{$folder.Name}
            $entry.ToolTip=$folder.FullName
            [void]$ui.Templates.Items.Add($entry)
            if($entry.Tag -eq $old){Set-TemplateSelection $entry}
        }
    }
    $ui.Manage.IsEnabled=$null -ne $ui.Templates.SelectedItem
}
function Read-Template($path){
    $file=Get-Item -LiteralPath $path
    if($file.Length -gt 524288 -or $file.Attributes -band [IO.FileAttributes]::ReparsePoint){throw $file.Name}
    Convert-TemplateHtml ([IO.File]::ReadAllText($path))
}
function Convert-TemplateHtml([string]$html){
    if($html.Length -gt 524288){throw (L 'Unsupported template HTML')}
    # Keep only the message body. Office exports commonly include non-XML meta tags.
    $html=$html.Trim() -replace '(?is)^<!doctype\s+html\s*>\s*',''
    if($html -match '(?is)^<html\b[^>]*>\s*(?:<head\b[^>]*>.*?</head>\s*)?(<body\b[^>]*>.*</body>)\s*</html>$'){
        $html='<html>'+$Matches[1]+'</html>'
    }
    $html=$html -replace '(?i)<br\s*>','<br />' -replace '&nbsp;','&#160;' -replace '(?i)<(img|hr)\b([^<>]*?)(?<!/)>','<$1$2 />'
    # Normalize unescaped query separators in links without double-encoding entities.
    $html=$html -replace '&(?=[a-zA-Z0-9_.-]+=)','&amp;'
    if($html -notmatch '^<html>'){$html="<html><body>$html</body></html>"}
    $xml=[xml]::new()
    $xml.PreserveWhitespace=$true
    $xml.XmlResolver=$null
    $settings=[Xml.XmlReaderSettings]::new()
    $settings.DtdProcessing='Prohibit'
    $reader=[Xml.XmlReader]::Create([IO.StringReader]::new($html), $settings)
    try{$xml.Load($reader)}catch{throw (L 'Unsupported template HTML')}finally{$reader.Dispose()}
    $body=$xml.SelectSingleNode('/html/body')
    if(!$body -or $xml.SelectNodes('/html/*').Count -ne 1 -or $xml.SelectNodes('//*').Count -gt 5000){throw (L 'Unsupported template HTML')}
    $advanced=$false
    $errorText=L 'Unsupported template HTML'
    if($xml.SelectSingleNode('//comment()|//processing-instruction()') -or $html -match '<!'){throw $errorText}
    foreach($node in $xml.SelectNodes('//*')){
        $tag=$node.Name
        if($tag -cnotin 'html','body','br','strong','em','u','a','span','b','i','p','div','table','tbody','tr','td','th','img','hr'){throw "$errorText · $tag"}
        if($tag -in 'b','i','p','div','table','tbody','tr','td','th','img','hr'){$advanced=$true}
        foreach($attr in $node.Attributes){
            $v=$attr.Value
            switch -CaseSensitive ($attr.Name){
                href {if($v -match '^(mailto:|tel:)|\{'){$advanced=$true}
                    if($tag -ne 'a' -or $v -notmatch '^(https?://|mailto:|tel:)' -or $v -match '[\x00-\x20]'){throw $errorText}}
                src {if($tag -ne 'img' -or $v -notmatch '^https://' -or !([uri]$v).Host){throw $errorText}}
                style {
                    if($v -match '[^a-z0-9 #;:.,%()\-]' -or $v -match 'url|expression|behavior|binding'){throw $errorText}
                    foreach($rule in $v.Split(';')){
                        if($rule.Trim() -and $rule -notmatch '^\s*(color|background-color|font-(size|family|style|weight)|text-(align|decoration)|alignment-baseline|vertical-align|line-height|white-space|display|((min|max)-)?(width|height)|border(-[a-z]+)?|padding(-[a-z]+)?|margin(-[a-z]+)?)\s*:'){throw $errorText}
                    }
                    if($tag -ne 'span' -or $v -notmatch '^color:#[0-9A-F]{6};font-size:\d+pt$'){$advanced=$true}
                }
                lang {if($v -notmatch '^[a-z0-9-]+$'){throw $errorText}}
                default {
                    if($attr.Name -cnotin 'width','height','alt','title','cellspacing','cellpadding','role','align','border','colspan','valign'){throw "$errorText · $($attr.Name)"}
                    $advanced=$true
                }
            }
        }
    }
    $paragraph=[Windows.Documents.Paragraph]::new()
    Add-PreviewNodes $paragraph $body 0
    [pscustomobject]@{Paragraph=$paragraph; Html=$html; Advanced=$advanced}
}
function Set-Draft($editor,$draft){
    $editor.IsReadOnly=$false
    $editor.Document.Blocks.Clear()
    $editor.Document.Blocks.Add($draft.Paragraph)
    $editor.Tag='edited'
    $editor.Document.Tag=$draft.Html
    $editor.IsReadOnly=$draft.Advanced
    $editor.ToolTip=if($draft.Advanced){L 'Edit this layout with HTML'}
    Update-Toolbar
}
function Get-DraftHtml($editor){
    if($editor.Document.Tag){return $editor.Document.Tag}
    Convert-Reply $editor.Document.Blocks
}
function Update-Toolbar {
    $editable=!(Editor).IsReadOnly
    $ui.FormatBar.IsEnabled=$ui.Token.IsEnabled=$editable
    $ui.Source.Content=if($editable){'HTML'}else{'HTML ✎'}
}
$ui.Tabs.Add_SelectionChanged({Update-Toolbar})
foreach($ed in $ui.Internal,$ui.External){
    $ed.Add_TextChanged({$this.Document.Tag=$null})
}
function Import-Template($dir){
    $external=Read-Template (Join-Path $dir 'external.html')
    $internal=Read-Template (Join-Path $dir 'internal.html')
    Set-Draft $ui.External $external
    Set-Draft $ui.Internal $internal
    $ui.External.Tag=$ui.Internal.Tag='saved'
}
function New-TemplatePath($name){
    if(!$name -or $name.StartsWith('.') -or $name.Length -gt 80 -or $name -match '[. ]$|^(con|prn|aux|nul|com\d|lpt\d)(\.|$)' -or $name.IndexOfAny([IO.Path]::GetInvalidFileNameChars()) -ge 0){throw (L 'Invalid template name')}
    $dir=Join-Path $templateRoot $name
    if(Test-Path -LiteralPath $dir){throw (L 'Choose a new template name')}
    $dir
}
function Save-Template($name,$external,$internal){
    $dir=New-TemplatePath $name
    if($null -eq $external){
        $external=Get-DraftHtml $ui.External
        $internal=Get-DraftHtml $ui.Internal
    }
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
    Set-TemplateSelection ($ui.Templates.Items | Where-Object Tag -eq $dir)
    $ui.External.Tag=$ui.Internal.Tag='saved'
}
$ui.Folder.Add_Click({Guard {
    $null=[IO.Directory]::CreateDirectory($templateRoot)
    Invoke-Item -LiteralPath $templateRoot
}})
$ui.Save.Add_Click({Guard {
    $name=[Microsoft.VisualBasic.Interaction]::InputBox((L 'Template name'),$ui.Save.Content).Trim()
    if($name){Save-Template $name}
}})
$ui.Templates.Add_SelectionChanged({
    $ui.Manage.IsEnabled=$null -ne $ui.Templates.SelectedItem
    if($script:syncTemplates -or !$_.AddedItems.Count){return}
    $previous=$_.RemovedItems[0]
    Guard {
        $loaded=$false
        try{
            if(!(Confirm-ReplaceDrafts)){return}
            Import-Template $ui.Templates.SelectedItem.Tag
            $loaded=$true
        }finally{
            if(!$loaded){Set-TemplateSelection $previous}
        }
    }
})
$ui.NewTemplate.Add_Click({Guard {
    if(!(Confirm-ReplaceDrafts)){return}
    Set-TemplateSelection $null
    foreach($editor in $ui.External,$ui.Internal){
        $editor.IsReadOnly=$false
        $editor.ToolTip=$null
        $editor.Document=[Windows.Documents.FlowDocument]::new()
        $editor.Tag='blank'
    }
    $ui.Tabs.SelectedIndex=0
    Update-Toolbar
    [void]$ui.External.Focus()
}})

function Edit-Source {
    $editor=Editor
    $dialog=[Windows.Window]::new()
    $dialog.Owner=$window
    $dialog.WindowStartupLocation='CenterOwner'
    $dialog.Title="HTML · "+$ui.Tabs.SelectedItem.Header
    $dialog.Width=[Math]::Min(800,$window.ActualWidth)
    $dialog.Height=[Math]::Min(530,$window.ActualHeight)
    $panel=[Windows.Controls.DockPanel]::new()
    $panel.Margin=14
    $dialog.Content=$panel
    $buttons=[Windows.Controls.WrapPanel]::new()
    [Windows.Controls.DockPanel]::SetDock($buttons,'Bottom')
    [void]$panel.Children.Add($buttons)
    $source=[Windows.Controls.TextBox]::new()
    $source.FontFamily='Consolas'
    $source.TextWrapping='Wrap'
    $source.AcceptsReturn=$true
    $source.VerticalScrollBarVisibility='Auto'
    $source.Padding=10
    $source.Text=Get-DraftHtml $editor
    [void]$panel.Children.Add($source)
    foreach($key in 'Use HTML','Import HTML','Convert to text','Cancel'){
        $button=[Windows.Controls.Button]::new()
        $button.Content=L $key
        $button.Margin='0,10,8,0'
        $button.Padding='12,7'
        $button.Tag=$key
        $button.Add_Click({
            try{
                switch($this.Tag){
                    'Cancel' {$dialog.Close()}
                    'Import HTML' {
                        $path=Pick $false 'html'
                        if($path){$source.Text=(Read-Template $path).Html}
                    }
                    'Use HTML' {
                        $draft=Convert-TemplateHtml $source.Text
                        Set-Draft $editor $draft
                        $dialog.Close()
                    }
                    'Convert to text' {
                        $draft=Convert-TemplateHtml $source.Text
                        if([Windows.MessageBox]::Show($dialog,(L 'Remove HTML layout and formatting?'),'HTML','YesNo','Question','No') -eq 'Yes'){
                            $plain=[Windows.Documents.TextRange]::new($draft.Paragraph.ContentStart,$draft.Paragraph.ContentEnd).Text
                            $editor.IsReadOnly=$false
                            $editor.Document.Blocks.Clear()
                            $editor.AppendText($plain)
                            $editor.ToolTip=$null
                            Update-Toolbar
                            $dialog.Close()
                        }
                    }
                }
            }catch{[void][Windows.MessageBox]::Show($dialog,$_.Exception.Message,'HTML')}
        })
        [void]$buttons.Children.Add($button)
    }
    [void]$dialog.ShowDialog()
}
$ui.Source.Add_Click({Guard {Edit-Source}})

function Default-File {
    Join-Path $templateRoot ('.default-'+$ui.Lang.SelectedItem.Tag.Code+'.txt')
}
function Default-Key($path){
    (Split-Path (Split-Path $path) -Leaf)+'/'+(Split-Path $path -Leaf)
}
function Select-Default {
    $file=Default-File
    if(!(Test-Path -LiteralPath $file)){return}
    $name=[IO.File]::ReadAllText($file)
    foreach($option in $ui.Templates.Items){
        if((Default-Key $option.Tag) -eq $name){
            if($ui.External.Tag -eq 'default' -and $ui.Internal.Tag -eq 'default'){
                Set-TemplateSelection $option
                Import-Template $option.Tag
                $ui.External.Tag=$ui.Internal.Tag='default'
            }
            break
        }
    }
}
function Manage-Template($action,$dir,$name){
    $personal=(Split-Path $dir) -eq $templateRoot
    if(!$personal -and $action -in 'Rename','Delete'){throw (L 'Built-in template')}
    $null=[IO.Directory]::CreateDirectory($templateRoot)
    $file=Default-File
    $key=Default-Key $dir
    $current=(Test-Path -LiteralPath $file) -and [IO.File]::ReadAllText($file) -eq $key
    $destination=$dir
    switch($action){
        'Set default' {[IO.File]::WriteAllText($file,$key)}
        'Reset default' { [IO.File]::Delete($file) }
        'Duplicate' {
            $a=Read-Template (Join-Path $dir 'external.html')
            $b=Read-Template (Join-Path $dir 'internal.html')
            Save-Template $name $a.Html $b.Html
            Import-Template $ui.Templates.SelectedItem.Tag
            return
        }
        'Rename' {
            $destination=New-TemplatePath $name
            [IO.Directory]::Move($dir,$destination)
            if($current){[IO.File]::WriteAllText($file,(Default-Key $destination))}
        }
        'Delete' {
            $trash=Join-Path $templateRoot '.trash'
            $null=[IO.Directory]::CreateDirectory($trash)
            [IO.Directory]::Move($dir,(Join-Path $trash ((Split-Path $dir -Leaf)+'-'+[guid]::NewGuid())))
            if($current){[IO.File]::Delete($file)}
            $destination=$null
        }
    }
    Update-Templates
    if($destination){Set-TemplateSelection ($ui.Templates.Items | Where-Object Tag -eq $destination)}
    $ui.Status.Text=(L $action)+' · '+(Split-Path $dir -Leaf)
}
function Request-TemplateName($operation){
    [Microsoft.VisualBasic.Interaction]::InputBox((L 'Template name'),(L $operation)).Trim()
}
$ui.Manage.Add_Click({
    $option=$ui.Templates.SelectedItem
    if(!$option){return}
    $menu=[Windows.Controls.ContextMenu]::new()
    foreach($key in 'Duplicate','Rename','Delete','Set default','Reset default'){
        $item=[Windows.Controls.MenuItem]::new()
        $item.Header=L $key
        $item.Tag=$key
        $item.IsEnabled=$key -notin 'Delete','Rename' -or (Split-Path $option.Tag) -eq $templateRoot
        $item.Add_Click({
            $action=$this.Tag
            $path=$ui.Templates.SelectedItem.Tag
            Guard {
                if($action -eq 'Duplicate' -and !(Confirm-ReplaceDrafts)){return}
                $name=$null
                if($action -in 'Rename','Duplicate'){
                    $name=Request-TemplateName $action
                    if(!$name){return}
                }
                if($action -eq 'Delete' -and [Windows.MessageBox]::Show($window,((L 'Move template to trash?')+"`n"+$path),(L 'Delete'),'YesNo','Question','No') -ne 'Yes'){return}
                Manage-Template $action $path $name
            }
        })
        [void]$menu.Items.Add($item)
    }
    $ui.Manage.Tag=$menu
    $menu.PlacementTarget=$ui.Manage
    $menu.Placement='Bottom'
    $menu.IsOpen=$true
})

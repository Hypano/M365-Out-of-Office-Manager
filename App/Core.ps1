function New-Demo {
    $i=0
    foreach($name in 'Alex River','Jamie Lake','Morgan Stone','Robin West','Taylor Hill','Sam Brook','Support','Finance','Office','Sales'){
        $i++
        $first,$last=$name.Split(' ')
        $mail=$name.Replace(' ','.').ToLower()+'@example.com'
        $state=@('Enabled','Disabled','Scheduled','Disabled')[$i%4]
        [pscustomobject]@{DisplayName=$name; Email=$mail; FirstName=$(if($last){$first}); LastName=$last
            Type=$(if($last){1}else{2}); Config=@{AutoReplyState=$state; InternalMessage='<p>Demo</p>'; ExternalMessage='<p>Demo</p>'; ExternalAudience='All'; StartTime=[datetime]::Today.AddDays(1); EndTime=[datetime]::Today.AddDays(4)}}
    }
}
function Read-Time($date,$time,$zone=[TimeZoneInfo]::Local){
    if(!$date -or $time -notmatch '^(?:[01]\d|2[0-3]):[0-5]\d$'){throw 'Invalid date / HH:mm'}
    $t=[datetime]::SpecifyKind($date.Date.Add([timespan]::Parse($time)), 'Unspecified')

    if($zone.IsInvalidTime($t) -or $zone.IsAmbiguousTime($t)){throw "DST / $($zone.DisplayName) / $t"}
    $t
}
function Convert-LocalTime($wall,$zone){
    $local=[TimeZoneInfo]::ConvertTime($wall,$zone,[TimeZoneInfo]::Local)
    if([TimeZoneInfo]::Local.IsAmbiguousTime($local)){throw "DST / $local"}
    [datetime]::SpecifyKind($local,'Unspecified')
}
function Expand-Reply($html,$box,$config){
    [regex]::Replace($html,'\{(\w+)\}',{
        param($m)
        $key=$m.Groups[1].Value
        $value=switch($key){
            {$_ -in 'Domain','FullDomain'} {
                if($box.Email -match '^[^@\s]+@([^@\s]+)$'){
                    $domain=$Matches[1]
                    if($key -eq 'FullDomain'){$domain}
                    else{$domain -replace '\.[^.]+$',''}
                }
            }
            StartDate {if($config.StartTime){$config.StartTime.ToShortDateString()}}
            {$_ -in 'ReturnDate','EndDate'} {if($config.EndTime){$config.EndTime.ToShortDateString()}}
            {$_ -in 'DisplayName','Email','FirstName','LastName'} {$box.$key}
        }
        if(!$value){throw "$($box.Email) / {$key}"}
        [Net.WebUtility]::HtmlEncode($value)
    })
}
function Convert-Inlines($items,$underlined=$false){
    $s=''
    foreach($item in $items){
        if($item -is [Windows.Documents.Run]){
            $v=[Net.WebUtility]::HtmlEncode($item.Text) -replace '\r\n?|\n|\u2028|\u2029','<br />'
            $color=$item.Foreground.Color.ToString().Substring(3)
            $size=[math]::Round($item.FontSize*.75)
            if($item.FontWeight.ToOpenTypeWeight() -ge 600){$v="<strong>$v</strong>"}
            if($item.FontStyle -eq 'Italic'){$v="<em>$v</em>"}
            if($underlined -or $item.TextDecorations.Count){$v="<u>$v</u>"}
            $s+="<span style='color:#$color;font-size:${size}pt'>$v</span>"
        }elseif($item -is [Windows.Documents.LineBreak]){$s+='<br />'}
        elseif($item -is [Windows.Documents.Span]){
            $v=Convert-Inlines $item.Inlines ($underlined -or $item.TextDecorations.Count -gt 0)
            if($item -is [Windows.Documents.Hyperlink] -and $item.NavigateUri.AbsoluteUri -match '^https?://'){
                $url=[Net.WebUtility]::HtmlEncode($item.NavigateUri.AbsoluteUri)
                $v="<a href='$url'>$v</a>"
            }
            $s+=$v
        }else{throw 'Unsupported object'}
    }
    $s
}
function Convert-Paragraphs($blocks){
    foreach($block in $blocks){
        if($block -is [Windows.Documents.Paragraph]){
            Convert-Inlines $block.Inlines
        }elseif($block -is [Windows.Documents.Section]){Convert-Paragraphs $block.Blocks}
        else{throw 'Unsupported layout / Ctrl+Shift+V'}
    }
}
function Convert-Reply($blocks){
    $body=@(Convert-Paragraphs $blocks) -join '<br />'
    "<html><body>$body</body></html>"
}
function Get-Fingerprint($c){
    @('AutoReplyState','InternalMessage','ExternalMessage','ExternalAudience','StartTime','EndTime').ForEach({[string]$c.$_}) -join [char]0
}
function Test-Protected($c){
    $c.AutoReplyState -eq 'Enabled' -or ($c.AutoReplyState -eq 'Scheduled' -and $c.EndTime -gt (Get-Date))
}

function L($key){
    $value=$ui.Lang.SelectedItem.Tag.Pack.PSObject.Properties[$key].Value
    if($value -is [string] -and $value.Trim()){return $value}
    $key
}

function Set-DraftLanguage {
    foreach($name in 'Internal','External'){
        $editor=$ui[$name]
        if($editor.Tag -in 'edited','saved','blank'){continue}
        $editor.Tag='loading'
        try{
            $editor.IsReadOnly=$false
            $editor.ToolTip=$null
            $editor.Document.Blocks.Clear()
            $editor.AppendText((L ($name+'Draft')))
        }finally{$editor.Tag='default'}
    }
}

function Initialize-Language {
    $culture=[cultureinfo]::CurrentUICulture
    $languages=@(foreach($file in Get-ChildItem -LiteralPath "$PSScriptRoot/../Languages" -Filter '*.json' -File -ErrorAction Ignore){
        try{
            $pack=Get-Content -LiteralPath $file.FullName -Raw -Encoding UTF8 | ConvertFrom-Json -ErrorAction Stop
            foreach($key in 'Language','InternalDraft','ExternalDraft'){
                if($pack.$key -isnot [string] -or !$pack.$key.Trim()){throw $key}
            }
            $pattern=$pack.'Shared draft · {0} mailboxes'
            if($pattern){$null=$pattern -f 2}
            [pscustomobject]@{Code=$file.BaseName; Label=$pack.Language; Pack=$pack}
        }catch{Write-Warning "Invalid language file: $($file.Name)"}
    })
    if(!$languages.Count){
        [void][Windows.MessageBox]::Show('Restore at least one valid JSON file in Languages.','M365')
        throw 'Missing language files'
    }
    foreach($editor in $ui.Internal,$ui.External){
        $editor.Add_TextChanged({if($this.Tag -ne 'loading'){$this.Tag='edited'}})
    }
    foreach($entry in $languages){
        $option=[Windows.Controls.ComboBoxItem]::new()
        $option.Content=$entry.Label
        $option.Tag=$entry
        [void]$ui.Lang.Items.Add($option)
    }
    $ui.Lang.Add_SelectionChanged({
        if(!$this.SelectedItem){return}
        Set-DraftLanguage
        Translate
        Guard {Select-Default}
        Update-Toolbar
    })
    foreach($code in $culture.Name,$culture.TwoLetterISOLanguageName,'en',$languages[0].Code){
        $match=$languages | Where-Object Code -eq $code | Select-Object -First 1
        if($match){$ui.Lang.SelectedIndex=[array]::IndexOf($languages,$match); break}
    }
}

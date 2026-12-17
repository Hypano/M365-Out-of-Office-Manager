function Read-Config($email){
    $c=Get-MailboxAutoReplyConfiguration -Identity $email -ErrorAction Stop
    if(!$c -or $c.AutoReplyState -notin 'Disabled','Scheduled','Enabled'){throw "Configuration / $email"}
    $result=@{}
    foreach($key in 'AutoReplyState','InternalMessage','ExternalMessage','ExternalAudience','StartTime','EndTime'){
        $result[$key]=$c.$key
    }
    $result
}
function Open-Session($phase){
    if(!(Get-Module -ListAvailable ExchangeOnlineManagement)){throw 'Install-Module ExchangeOnlineManagement -Scope CurrentUser'}
    Import-Module ExchangeOnlineManagement -Global
    $phase.SigningIn=$true
    try{
        Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop | Out-Null
    }finally{$phase.SigningIn=$false}
    $info=@(Get-ConnectionInformation | Where-Object State -eq Connected)
    if($info.Count -ne 1){throw 'Expected one active Exchange session'}
    $boxes=foreach($m in Get-EXOMailbox -ResultSize Unlimited -RecipientTypeDetails UserMailbox,SharedMailbox -ErrorAction Stop){
        $email=[string]$m.PrimarySmtpAddress
        if(!$email){continue}
        $user=$null
        if($m.RecipientTypeDetails -eq 'UserMailbox'){
            try{$user=Get-User -Identity $email -ErrorAction Stop}catch{}
        }
        try{$config=Read-Config $email}catch{$config=$null}
        [pscustomobject]@{Email=$email; DisplayName=$m.DisplayName; FirstName=$user.FirstName; LastName=$user.LastName
            Type=$(if($m.RecipientTypeDetails -eq 'SharedMailbox'){2}else{1}); Config=$config}
    }
    [pscustomobject]@{Account=$info[0].UserPrincipalName; Boxes=@($boxes)}
}
function Write-Reply($row){
    $current=Read-Config $row.Email
    if((Get-Fingerprint $current) -cne (Get-Fingerprint $row.Before)){throw 'Changed / reconnect'}
    $params=@{}
    foreach($key in 'AutoReplyState','ExternalAudience','InternalMessage','ExternalMessage','StartTime','EndTime'){
        if($row.Next.ContainsKey($key) -and $null -ne $row.Next[$key]){$params[$key]=$row.Next[$key]}
    }
    Set-MailboxAutoReplyConfiguration -Identity $row.Email @params -ErrorAction Stop -Confirm:$false | Out-Null
    Read-Config $row.Email
}

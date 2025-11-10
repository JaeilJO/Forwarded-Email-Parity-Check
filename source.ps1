$mailboxes = Get-Mailbox -RecipientTypeDetails UserMailbox -ResultSize Unlimited | Select-Object DisplayName,PrimarySmtpAddress,ForwardingAddress, ForwardingSmtpAddress
$results = @()
 
foreach ($mailbox in $mailboxes) {
    $displayName = $mailbox.DisplayName
    $userEmail = $mailbox.PrimarySmtpAddress
    $forwardingAddress = $mailbox.ForwardingAddress
    $forwardingSmtpAddress = $mailbox.ForwardingSmtpAddress
    $forwardEmail = ""
 
    # forwardingAddress가 있는 경우 (내부 사용자를 Forwarding 하는 경우)
    if ($forwardingAddress){
        $forwardEmail = (Get-MailContact -Identity $forwardingAddress -ErrorAction Stop).ExternalEmailAddress
    }
    # forwardingSmtpAddress가 있는 경우 (외부 사용자를 Forwarding 하는 경우)
    elseif ($forwardingSmtpAddress) {
        $forwardEmail = ($forwardingSmtpAddress -join ", ")  
    }
    else{
        $forwardEmail = ""
    }
 
   $results += [pscustomobject]@{
        "User Display Name"  = $displayName
        "User Email"         = $userEmail
        # forwardEmail 앞에 SMTP: 혹은 smtp: 가 붙기 때문에 가독성을 위해 제외했습니다.
        "Forwarding Contact" = $forwardEmail -replace '^(smtp:|SMTP:)', ''
    }
   
}
 
$results | Export-Csv -Path "C:\Users\Public\UserMailbox.csv" -NoTypeInformation -Encoding UTF8BOM
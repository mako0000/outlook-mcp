[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'

[Console]::InputEncoding = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

# Outlook constants
$OL_MAIL_ITEM = 0
$OL_FOLDER_INBOX = 6
$OL_FOLDER_SENT_MAIL = 5
$OL_FOLDER_DRAFTS = 16
$OL_FOLDER_DELETED_ITEMS = 3
$OL_FOLDER_OUTBOX = 4
$OL_IMPORTANCE_LOW = 0
$OL_IMPORTANCE_NORMAL = 1
$OL_IMPORTANCE_HIGH = 2

function Send-Response {
    param([Parameter(Mandatory = $true)] $Object)
    $json = $Object | ConvertTo-Json -Compress -Depth 10
    Write-Output $json
}

function Get-DefaultFolderId {
    param([string] $Name)
    switch ($Name.ToLower()) {
        'inbox'   { return $OL_FOLDER_INBOX }
        'sent'    { return $OL_FOLDER_SENT_MAIL }
        'drafts'  { return $OL_FOLDER_DRAFTS }
        'deleted' { return $OL_FOLDER_DELETED_ITEMS }
        'outbox'  { return $OL_FOLDER_OUTBOX }
        default   { throw "Unknown folder: $Name" }
    }
}

function Get-AddressString {
    param($Value)
    if ($null -eq $Value) { return '' }
    $values = @($Value)
    $addresses = @()
    foreach ($value in $values) {
        if ($null -eq $value) { continue }
        foreach ($part in ("$value" -split '[;,]')) {
            $address = $part.Trim()
            if ($address -and ($addresses -notcontains $address)) {
                $addresses += $address
            }
        }
    }
    return ($addresses -join ';')
}

function Read-Emails {
    param($Request)

    $limit = [Math]::Min([Math]::Max(1, [int]$Request.limit), 50)
    $folderName = if ($Request.folder) { $Request.folder } else { 'inbox' }
    $unreadOnly = [bool]$Request.unread_only
    $includeBody = [bool]$Request.include_body

    $sinceHours = $null
    if ($Request.PSObject.Properties['since_hours'] -and $Request.since_hours -ne $null) {
        $sinceHours = [int]$Request.since_hours
    }

    $search = $null
    if ($Request.PSObject.Properties['search'] -and $Request.search -ne $null) {
        $search = [string]$Request.search
    }

    $folderId = Get-DefaultFolderId -Name $folderName
    $folder = $script:Namespace.GetDefaultFolder($folderId)
    $items = $folder.Items
    $items.Sort("[ReceivedTime]", $true)

    if ($unreadOnly) {
        $items = $items.Restrict("[UnRead] = 1")
    }

    $cutoff = $null
    if ($sinceHours) {
        $cutoff = (Get-Date).AddHours(-$sinceHours)
    }

    $messages = @()

    foreach ($item in $items) {
        if ($messages.Count -ge $limit) {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($item)
            break
        }

        if ($cutoff -and $item.ReceivedTime -lt $cutoff) {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($item)
            break
        }

        if ($search) {
            $subject = if ($item.Subject) { $item.Subject } else { '' }
            $body = if ($item.Body) { $item.Body } else { '' }
            if (-not ($subject -like "*$search*" -or $body -like "*$search*")) {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($item)
                continue
            }
        }

        $bodyText = $null
        $previewText = $null
        if ($includeBody) {
            $bodyText = $item.Body
            if ($bodyText -and $bodyText.Length -gt 10000) {
                $bodyText = $bodyText.Substring(0, 10000) + "`n... [truncated]"
            }
        }
        else {
            $previewText = if ($item.Body) {
                $max = [Math]::Min(200, $item.Body.Length)
                $item.Body.Substring(0, $max)
            } else { '' }
        }

        $msg = [PSCustomObject]@{
            id = $item.EntryID
            subject = $item.Subject
            fromName = $item.SenderName
            fromEmail = $item.SenderEmailAddress
            receivedDateTime = $item.ReceivedTime.ToString('yyyy-MM-ddTHH:mm:ss')
            isRead = -not $item.UnRead
            body = $bodyText
            preview = $previewText
        }

        $messages += $msg
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($item)
    }

    if ($items) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($items)
    }
    if ($folder) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($folder)
    }

    return @{ success = $true; messages = $messages }
}

function New-Email {
    param($Request)

    $to = Get-AddressString -Value $Request.to
    $cc = Get-AddressString -Value $Request.cc
    $bcc = Get-AddressString -Value $Request.bcc

    if ([string]::IsNullOrWhiteSpace($to)) {
        return @{ success = $false; error = "At least one 'to' recipient is required." }
    }

    $subject = if ($Request.subject) { [string]$Request.subject } else { '' }
    $body = if ($Request.body) { [string]$Request.body } else { '' }
    $isHtml = [bool]$Request.is_html
    $sendMail = [bool]$Request.send

    $importance = $OL_IMPORTANCE_NORMAL
    if ($Request.PSObject.Properties['importance'] -and $Request.importance) {
        switch ("$($Request.importance)".ToLower()) {
            'low' { $importance = $OL_IMPORTANCE_LOW }
            'high' { $importance = $OL_IMPORTANCE_HIGH }
        }
    }

    $mail = $null
    try {
        $mail = $script:Outlook.CreateItem($OL_MAIL_ITEM)
        $mail.To = $to
        if ($cc) { $mail.CC = $cc }
        if ($bcc) { $mail.BCC = $bcc }
        $mail.Subject = $subject

        if ($isHtml) {
            $mail.HTMLBody = $body
        }
        else {
            $mail.Body = $body
        }

        $mail.Importance = $importance

        $attachmentCount = 0
        if ($Request.PSObject.Properties['attachments'] -and $Request.attachments) {
            foreach ($attachment in $Request.attachments) {
                $path = ("$attachment").Trim()
                if ([string]::IsNullOrWhiteSpace($path)) { continue }
                if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
                    return @{ success = $false; error = "Attachment not found: $path" }
                }
                # 7 = olByValue, keeps a copy of the file inside the message
                [void]$mail.Attachments.Add($path, 7)
                $attachmentCount++
            }
        }

        $entryId = ''
        try { $entryId = [string]$mail.EntryID } catch { }

        $folderPath = ''
        try { $folderPath = [string]$mail.Parent.FolderPath } catch { }

        $status = 'draft'
        if ($sendMail) {
            $mail.Send()
            $status = 'sent'
            $folderPath = ''
        }
        else {
            $mail.Save()
            try { $folderPath = [string]$mail.Parent.FolderPath } catch { }
            try { $entryId = [string]$mail.EntryID } catch { }
        }

        $email = [PSCustomObject]@{
            entryId = $entryId
            subject = $subject
            to = $to
            cc = $cc
            bcc = $bcc
            status = $status
            folderPath = $folderPath
            attachments = $attachmentCount
            createdDateTime = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss')
        }

        return @{ success = $true; email = $email }
    }
    finally {
        if ($mail) {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($mail)
        }
    }
}

# Initialize Outlook COM objects
try {
    $script:Outlook = New-Object -ComObject Outlook.Application
    $script:Namespace = $script:Outlook.GetNamespace("MAPI")
    Send-Response -Object @{ ready = $true }
}
catch {
    Send-Response -Object @{ ready = $false; error = $_.Exception.Message }
    exit 1
}

# Process JSON requests on stdin until EOF
while ($true) {
    $line = $null
    try {
        $line = [Console]::In.ReadLine()
    }
    catch {
        break
    }

    if ($line -eq $null) { break }
    $line = $line.Trim()
    if ([string]::IsNullOrWhiteSpace($line)) { continue }

    try {
        $request = $line | ConvertFrom-Json

        if ($request.action -eq 'read_emails') {
            $response = Read-Emails -Request $request
            Send-Response -Object $response
        }
        elseif ($request.action -eq 'create_email') {
            $response = New-Email -Request $request
            Send-Response -Object $response
        }
        elseif ($request.action -eq 'exit') {
            Send-Response -Object @{ success = $true; message = 'exiting' }
            break
        }
        else {
            Send-Response -Object @{ success = $false; error = "Unknown action: $($request.action)" }
        }
    }
    catch {
        Send-Response -Object @{ success = $false; error = $_.Exception.Message }
    }
}

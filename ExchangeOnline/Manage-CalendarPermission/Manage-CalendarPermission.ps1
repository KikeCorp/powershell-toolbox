#requires -Version 7.4
<#
.SYNOPSIS
Audit or change an internal user's explicit primary calendar permission.
.DESCRIPTION
Connect to Exchange Online before use. Requires ExchangeOnlineManagement,
read access to mailbox, folder statistics and folder permissions, and the
specific Exchange RBAC write cmdlet requested. Does not grant delegation.
Run without parameters for the French menu. Use -WhatIf to simulate writes.
.PARAMETER Action
Get (default), Audit, Export, Add, Set, Remove, Import or Menu.
.PARAMETER Mailbox
One primary SMTP address, or several for Audit and Export.
.PARAMETER User
Internal user mailbox primary SMTP address. Optional filter for Get.
.PARAMETER AccessRights
One standard calendar role, required only with Add and Set.
.PARAMETER InputPath
UTF-8 semicolon CSV. Mailbox;User;Right means Add. Use
Action;Mailbox;User;Right for explicit actions. Remove needs an empty Right.
.PARAMETER OutputPath
New local CSV report, never overwritten. Required for Export.
.EXAMPLE
.\Manage-CalendarPermission.ps1 -Mailbox alex@example.org
.EXAMPLE
.\Manage-CalendarPermission.ps1 -Action Add -Mailbox alex@example.org -User kim@example.org -AccessRights Reviewer -WhatIf
.EXAMPLE
.\Manage-CalendarPermission.ps1 -Action Import -InputPath ./examples/changes.csv -WhatIf
#>
[CmdletBinding(SupportsShouldProcess,ConfirmImpact='High')]
param(
    [ValidateSet('Menu','Get','Audit','Export','Add','Set','Remove','Import')]
    [string]$Action='Get',
    [string[]]$Mailbox,
    [string]$User,
    [string]$AccessRights,
    [string]$InputPath,
    [string]$OutputPath
)
$ErrorActionPreference = 'Stop'
$roles = @('Author','Contributor','Editor','None','NonEditingAuthor','Owner',
    'PublishingEditor','PublishingAuthor','Reviewer','AvailabilityOnly','LimitedDetails')

function Test-Address {
    param([string]$Address)
    if ($Address -notmatch '^[a-z0-9][a-z0-9._+%-]*@[a-z0-9.-]+\.[a-z]{2,}\z' -or
        $Address.Contains('..')) { throw "Expected a primary SMTP address: $Address" }
}

function New-Change {
    param([string]$Operation,[string]$Source,[string]$Recipient,[string]$Right)
    Test-Address $Source
    Test-Address $Recipient
    if ($Source -eq $Recipient) { throw 'Self assignment is not supported.' }
    if ($Operation -notin 'Add','Set','Remove') { throw 'Expected Add, Set or Remove.' }
    if ($Operation -eq 'Remove') {
        if ($Right) { throw 'Remove requires an empty Right.' }
    } elseif ($Right -notin $roles) { throw "Invalid calendar role: $Right" }
    [pscustomobject]@{Action=$Operation;Mailbox=$Source;User=$Recipient;Right=$Right}
}

function Read-Plan {
    param([string]$Path)
    $item = Get-Item -LiteralPath $Path
    if ($item -isnot [IO.FileInfo]) { throw 'Expected a CSV file.' }
    $parser = [Microsoft.VisualBasic.FileIO.TextFieldParser]::new($item.FullName,[Text.UTF8Encoding]::new($false,$true))
    $seen = @{}
    try {
        $parser.SetDelimiters(';')
        $header = $parser.ReadFields()
        $legacy = ($header.Count -eq 3 -and ($header -join ';') -eq 'Mailbox;User;Right')
        if (!$legacy -and ($header.Count -ne 4 -or ($header -join ';') -ne 'Action;Mailbox;User;Right')) {
            throw 'Invalid CSV header or delimiter.'
        }
        while (!$parser.EndOfData) {
            $fields = $parser.ReadFields()
            if ($fields.Count -ne $header.Count) { throw 'Invalid field count.' }
            if ($legacy) { $fields = @('Add') + $fields }
            $change = New-Change $fields[0] $fields[1] $fields[2] $fields[3]
            $key = "$($change.Mailbox)|$($change.User)"
            if ($seen.ContainsKey($key)) { throw "Duplicate pair: $key" }
            $seen[$key]=$true
            $change
        }
        if (!$seen.Count) { throw 'Empty plan.' }
    } finally { $parser.Dispose() }
}

function Get-VerifiedMailbox {
    param([string]$Address,[switch]$Recipient)
    Test-Address $Address
    $found = @(Get-EXOMailbox -PrimarySmtpAddress $Address -ErrorAction Stop)
    if ($found.Count -ne 1 -or [string]$found[0].PrimarySmtpAddress -ne $Address) {
        throw "Cannot verify primary address: $Address"
    }
    $allowed = if ($Recipient) { @('UserMailbox') } else { @('UserMailbox','SharedMailbox') }
    if ($found[0].RecipientTypeDetails -notin $allowed) { throw "Unsupported mailbox: $Address" }
    $found[0]
}

function Get-PrimaryCalendar {
    param([string]$Address)
    $account = Get-VerifiedMailbox $Address
    $folders = @(Get-EXOMailboxFolderStatistics -Identity $account.PrimarySmtpAddress -FolderScope Calendar -ErrorAction Stop |
        Where-Object { $_.FolderType -eq 'Calendar' })
    if ($folders.Count -ne 1 -or [string]$folders[0].FolderPath -notmatch '^/[^/\\:\r\n]+\z') {
        throw "Missing or ambiguous primary calendar: $Address"
    }
    $Address + ':' + $folders[0].FolderPath.Replace('/','\')
}

function Get-EntryLabel {
    param($Entry)
    $label = [string]$Entry.User
    if (!$label) { throw 'Missing permission principal.' }
    $label
}

function New-Result {
    param($Operation,$Folder,$Principal,$Before,$Requested,$After,$Flags,$Status)
    [pscustomobject]@{Utc=[datetime]::UtcNow.ToString('o');Action=$Operation;Folder=$Folder
        User=$Principal;Before=$Before;Requested=$Requested;After=$After
        SharingPermissionFlags=$Flags;Status=$Status}
}

function Get-CalendarInventory {
    param($Operation,[string[]]$Sources,[string]$FilterUser)
    foreach ($source in $Sources) {
        $folder = Get-PrimaryCalendar $source
        $query = @{Identity=$folder;ErrorAction='Stop'}
        if ($FilterUser) { Test-Address $FilterUser; $query.User=$FilterUser }
        $entries = @(Get-EXOMailboxFolderPermission @query)
        if (!$entries.Count) { throw "No permissions returned for $folder" }
        foreach ($entry in $entries) {
            $rights = $entry.AccessRights -join ','
            New-Result $Operation $folder (Get-EntryLabel $entry) $rights '' $rights ($entry.SharingPermissionFlags -join ',') 'Read'
        }
    }
}

function Invoke-Change {
    param($Change,[System.Management.Automation.PSCmdlet]$Caller)
    $folder = Get-PrimaryCalendar $Change.Mailbox
    $recipient = Get-VerifiedMailbox $Change.User -Recipient
    $query = @{Identity=$folder;User=[string]$recipient.PrimarySmtpAddress;ErrorAction='Stop'}
    $before = 'NotChecked'
    $flags = ''
    # Add never falls back to Set, even if Exchange reports an existing entry.
    if ($Change.Action -ne 'Add') {
        $entry = @(Get-EXOMailboxFolderPermission @query)
        if ($entry.Count -ne 1 -or !$entry[0].AccessRights -or
            !$entry[0].PSObject.Properties['SharingPermissionFlags']) { throw 'Unverified permission entry.' }
        $flags = $entry[0].SharingPermissionFlags -join ','
        if ($flags -and $flags -ne 'None') { throw "Review delegation manually: $flags" }
        $before = $entry[0].AccessRights -join ','
        if ($Change.Action -eq 'Set' -and $before -eq $Change.Right) {
            return New-Result $Change.Action $folder $Change.User $before $Change.Right $before $flags 'Unchanged'
        }
        if ($Change.Action -eq 'Remove') {
            $label = Get-EntryLabel $entry[0]
            $all = @(Get-EXOMailboxFolderPermission -Identity $folder -ErrorAction Stop)
            $matching = @($all | Where-Object { (Get-EntryLabel $_) -eq $label })
            if ($matching.Count -ne 1 -or $all.Count -lt 2) { throw 'Ambiguous principal in calendar ACL.' }
        }
    }
    $status = 'Declined'
    $after = 'NotChecked'
    if ($Caller.ShouldProcess("$folder / $($Change.User)","$($Change.Action) $before -> $($Change.Right)")) {
        switch ($Change.Action) {
            Add { Add-MailboxFolderPermission @query -AccessRights $Change.Right -Confirm:$false | Out-Null }
            Set { Set-MailboxFolderPermission @query -AccessRights $Change.Right -Confirm:$false | Out-Null }
            Remove { Remove-MailboxFolderPermission @query -Confirm:$false | Out-Null }
        }
        $status = 'Unconfirmed'
        try {
            if ($Change.Action -eq 'Remove') {
                $remaining = @(Get-EXOMailboxFolderPermission -Identity $folder -ErrorAction Stop)
                $matchesLeft = @($remaining | Where-Object { (Get-EntryLabel $_) -eq $label })
                if ($remaining.Count -eq ($all.Count-1) -and !$matchesLeft.Count) {
                    $status='Verified'; $after='Removed'
                }
            } else {
                $check = @(Get-EXOMailboxFolderPermission @query)
                if ($check.Count -eq 1) {
                    $after = $check[0].AccessRights -join ','
                    $flags = $check[0].SharingPermissionFlags -join ','
                    if ($after -eq $Change.Right -and (!$flags -or $flags -eq 'None')) { $status='Verified' }
                }
            }
        } catch { Write-Warning 'Write submitted but readback failed. Inspect the ACL before retrying.' }
    } elseif ($WhatIfPreference) { $status='Simulated' }
    New-Result $Change.Action $folder $Change.User $before $Change.Right $after $flags $status
}

function Show-CalendarMenu {
    $choices = @('Get','Add','Set','Remove','Export','Import','Audit')
    while ($true) {
        Write-Host '1 Consulter | 2 Ajouter | 3 Modifier | 4 Retirer | 5 Exporter | 6 Importer | 7 Auditer | 8 Quitter'
        $choice = Read-Host 'Choix'
        if ($choice -eq '8') { return }
        if ($choice -notmatch '^[1-7]$') { continue }
        $params = @{Action=$choices[([int]$choice-1)];WhatIf=[bool]$WhatIfPreference}
        if ($choice -eq '6') {
            $params.InputPath = Read-Host 'Fichier CSV'
        } else {
            $params.Mailbox = @((Read-Host 'Boîte(s) SMTP, séparées par une virgule') -split '\s*,\s*')
            if ($choice -in '2','3','4') { $params.User = Read-Host 'Bénéficiaire SMTP' }
            if ($choice -in '2','3') {
                for ($i=0;$i -lt $roles.Count;$i++) { Write-Host "$($i+1) $($roles[$i])" }
                $index = Read-Host 'Rôle'
                if ($index -notmatch '^([1-9]|10|11)$') { Write-Warning 'Rôle invalide'; continue }
                $params.AccessRights = $roles[([int]$index-1)]
            }
            if ($choice -eq '5') { $params.OutputPath = Read-Host 'Nouveau fichier CSV' }
        }
        try { & $PSCommandPath @params | Format-Table -AutoSize | Out-Host }
        catch { Write-Warning $_.Exception.Message }
    }
}

if (!$PSBoundParameters.ContainsKey('Action') -and !$PSBoundParameters.ContainsKey('Mailbox') -and
    !$User -and !$AccessRights -and !$InputPath -and !$OutputPath) { $Action='Menu' }
if ($Action -eq 'Menu') {
    if ($Mailbox -or $User -or $AccessRights -or $InputPath -or $OutputPath) { throw 'Menu accepts no operation arguments.' }
    Show-CalendarMenu
    return
}
if ($OutputPath) {
    $outputFile = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
    if ([IO.Path]::GetExtension($outputFile) -ne '.csv' -or (Test-Path -LiteralPath $outputFile) -or
        ![IO.Directory]::Exists([IO.Path]::GetDirectoryName($outputFile))) { throw 'Use a new CSV in an existing folder.' }
}
$results = [Collections.Generic.List[object]]::new()
$failure = $null
if ($Action -in 'Get','Audit','Export') {
    if (!$Mailbox -or ($Action -eq 'Get' -and $Mailbox.Count -ne 1) -or
        ($Action -eq 'Export' -and !$OutputPath) -or ($User -and $Action -ne 'Get') -or
        $AccessRights -or $InputPath) { throw 'Invalid inventory parameters.' }
    foreach ($source in $Mailbox) {
        try {
            foreach ($row in (Get-CalendarInventory $Action $source $User)) { $results.Add($row) }
        } catch {
            $failure = $_
            $results.Add((New-Result $Action $source $User '' '' '' '' 'ReadFailed'))
            Write-Warning $_.Exception.Message
        }
    }
} else {
    if ($Action -eq 'Import') {
        if (!$InputPath -or $Mailbox -or $User -or $AccessRights) { throw 'Import requires InputPath only, plus optional OutputPath.' }
        $plan = @(Read-Plan $InputPath)
    } else {
        if ($Mailbox.Count -ne 1 -or $InputPath) { throw 'A single mailbox is required.' }
        $plan = @(New-Change $Action $Mailbox[0] $User $AccessRights)
    }
    foreach ($change in $plan) {
        try {
            $row = Invoke-Change $change $PSCmdlet
            $results.Add($row)
            if ($row.Status -eq 'Unconfirmed') { $failure='Unconfirmed write. Check the calendar before continuing.'; break }
        } catch {
            $failure = $_
            $results.Add((New-Result $change.Action $change.Mailbox $change.User '' $change.Right '' '' 'FailedCheckState'))
            break
        }
    }
}
$results
if ($OutputPath -and !$WhatIfPreference) {
    $results | ForEach-Object {
        $safe = [ordered]@{}
        foreach ($prop in $_.PSObject.Properties) {
            $value = [string]$prop.Value
            if ($value -match '^\s*[=+@-]') { $value = "'" + $value }
            $safe[$prop.Name] = $value
        }
        [pscustomobject]$safe
    } | Export-Csv -LiteralPath $outputFile -Delimiter ';' -Encoding utf8BOM -NoTypeInformation -NoClobber
}
if ($failure) { throw $failure }

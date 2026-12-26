#requires -Version 7.4
# No network or Exchange session needed. Run in a fresh pwsh process.
$ErrorActionPreference='Stop'
$tool=Join-Path (Split-Path $PSScriptRoot) 'Manage-CalendarPermission.ps1'
$testState=@{Entries=@{}; Writes=0; Folder='Calendrier'; Denied=$false; Double=$false; Stale=$false; Log=@();Passed=0}
function Assert-True($Condition,$Label) {
    if (!$Condition) { throw "FAIL $Label" }
    $testState.Passed++
    Write-Host "PASS $Label"
}
function Assert-Rejected([scriptblock]$Run,$Label) {
    $oldCount=$testState.Writes
    $rejected=$false
    try { & $Run | Out-Null } catch { $rejected=$true }
    Assert-True ($rejected -and $oldCount -eq $testState.Writes) $Label
}
function Get-EXOMailbox {
    param($PrimarySmtpAddress)
    if ($PrimarySmtpAddress -eq 'unknown@example.org') { throw 'not found' }
    [pscustomobject]@{PrimarySmtpAddress=$PrimarySmtpAddress;RecipientTypeDetails='UserMailbox'}
}
function Get-EXOMailboxFolderStatistics {
    param($Identity,$FolderScope)
    if ($FolderScope -ne 'Calendar') { throw 'wrong scope' }
    [pscustomobject]@{FolderType='User Created';FolderPath='/Secondary'}
    if ($testState.Folder) {
        [pscustomobject]@{FolderType='Calendar';FolderPath=('/'+$testState.Folder)}
    }
    if ($testState.Double) { [pscustomobject]@{FolderType='Calendar';FolderPath='/Another'} }
}
function Get-EXOMailboxFolderPermission {
    param($Identity,$User)
    if ($testState.Denied) { throw 'denied' }
    if ($User) {
        if (!$testState.Entries.ContainsKey($User)) { throw 'missing entry' }
        $testState.Entries[$User]
    } else {
        foreach ($principal in 'Default','Anonymous') {
            [pscustomobject]@{User=$principal;AccessRights='None';SharingPermissionFlags=$null}
        }
        foreach ($item in $testState.Entries.Values) { $item }
    }
}
function Set-Fixture($Identity,$User,$Rights) {
    $testState.Writes++
    $testState.Log += "$Identity|$User|$Rights"
    if (!$testState.Stale) {
        $testState.Entries[$User]=[pscustomobject]@{User=$User;AccessRights=@($Rights);SharingPermissionFlags=$null}
    }
}
function Add-MailboxFolderPermission {
    param($Identity,$User,$AccessRights,$Confirm)
    if ($testState.Entries.ContainsKey($User)) { throw 'already exists' }
    Set-Fixture $Identity $User $AccessRights
}
function Set-MailboxFolderPermission {
    param($Identity,$User,$AccessRights,$Confirm)
    Set-Fixture $Identity $User $AccessRights
}
function Remove-MailboxFolderPermission {
    param($Identity,$User,$Confirm)
    $testState.Writes++
    $testState.Entries.Remove($User)
}
$box='alice@example.org'
$reader='bob@example.org'
$opts=@{Mailbox=$box;User=$reader;Confirm=$false}
$dir=[IO.Directory]::CreateTempSubdirectory()
try {
    $csv=Join-Path $dir.FullName 'plan.csv'
    $report=Join-Path $dir.FullName 'result.csv'
    $rows=@(& $tool -Mailbox $box)
    Assert-True ($rows.Count -eq 2 -and $rows[0].Folder -eq 'alice@example.org:\Calendrier') 'localized primary calendar, secondary first'
    $testState.Double=$true
    Assert-Rejected { & $tool @opts -Action Add -AccessRights Editor } 'ambiguous calendar'
    $testState.Double=$false
    $testState.Folder=''
    Assert-Rejected { & $tool @opts -Action Add -AccessRights Editor } 'no primary calendar'
    $testState.Folder='Kalender'
    $r=& $tool @opts -Action Add -AccessRights Editor -WhatIf -OutputPath $report
    Assert-True ($r.Status -eq 'Simulated' -and !$testState.Writes -and !(Test-Path $report)) 'WhatIf no write or report'
    $r=& $tool @opts -Action Add -AccessRights Reviewer
    Assert-True ($r.Status -eq 'Verified' -and $r.Folder -eq 'alice@example.org:\Kalender') 'Add verified'
    Assert-Rejected { & $tool @opts -Action Add -AccessRights Owner } 'existing entry never upgraded by Add'
    $r=& $tool @opts -Action Set -AccessRights Reviewer
    Assert-True ($r.Status -eq 'Unchanged' -and $testState.Writes -eq 1) 'unchanged'
    $r=& $tool @opts -Action Set -AccessRights Editor
    Assert-True ($r.Before -eq 'Reviewer' -and $r.After -eq 'Editor') 'Set readback'
    $testState.Entries[$reader].SharingPermissionFlags='Delegate'
    Assert-Rejected { & $tool @opts -Action Set -AccessRights Reviewer } 'delegate Set blocked'
    Assert-Rejected { & $tool @opts -Action Remove } 'delegate Remove blocked'
    $testState.Entries[$reader].SharingPermissionFlags=$null
    $testState.Denied=$true
    Assert-Rejected { & $tool @opts -Action Set -AccessRights Reviewer } 'denied read'
    $testState.Denied=$false
    $r=& $tool @opts -Action Remove
    Assert-True ($r.Status -eq 'Verified' -and $r.After -eq 'Removed') 'remove readback'
    Assert-Rejected { & $tool @opts -Action Remove } 'missing entry'
    Assert-Rejected { & $tool -Action Add -Mailbox $box -User Default -AccessRights Reviewer -Confirm:$false } 'special principal'
    Assert-Rejected { & $tool @opts -Action Add -AccessRights Bad } 'invalid role'
    $lines=@('Mailbox;User;Right',"$box;$reader;Owner","$box;c@example.org;AvailabilityOnly")
    ($lines + "$box;d@example.org;Unknown") | Set-Content $csv
    Assert-Rejected { & $tool -Action Import -InputPath $csv -Confirm:$false } 'invalid last row blocks whole plan'
    ($lines + "$box;BOB@example.org;Reviewer") | Set-Content $csv
    Assert-Rejected { & $tool -Action Import -InputPath $csv -Confirm:$false } 'duplicate'
    $lines | Set-Content $csv
    $r=@(& $tool -Action Import -InputPath $csv -Confirm:$false)
    Assert-True ($r.Count -eq 2 -and $r[0].After -eq 'Owner' -and $r[1].After -eq 'AvailabilityOnly') 'historical CSV'
    $r=@(& $tool -Action Export -Mailbox $box,'d@example.org' -OutputPath $report)
    Assert-True (@(Import-Csv $report -Delimiter ';').Count -eq 8) 'two mailboxes exported'
    Assert-Rejected { & $tool -Action Export -Mailbox $box -OutputPath $report } 'no overwrite'
    @('Action;Mailbox;User;Right',"Set;$box;$reader;Reviewer","Remove;$box;c@example.org;") | Set-Content $csv
    $r=@(& $tool -Action Import -InputPath $csv -Confirm:$false)
    Assert-True ($r[0].After -eq 'Reviewer' -and $r[1].After -eq 'Removed') 'explicit actions'
    $testState.Stale=$true
    $threw=$false
    try { & $tool @opts -Action Set -AccessRights Owner | Out-Null } catch { $threw=$true }
    Assert-True ($threw -and $testState.Entries[$reader].AccessRights[0] -eq 'Reviewer') 'unconfirmed write stops'
    $testState.Stale=$false
    $testState.Inputs=[Collections.Generic.Queue[string]]::new()
    foreach ($value in '2',$box,'first@example.org','6','2',$box,'second@example.org','10','8') {
        $testState.Inputs.Enqueue($value)
    }
    function Read-Host { $testState.Inputs.Dequeue() }
    function Out-Host { process {} }
    # Disable prompts only in this test process.
    $ConfirmPreference='None'
    & $tool -Action Menu 6>$null
    Assert-True ($testState.Log[-2] -like '*|first@example.org|Owner' -and
        $testState.Log[-1] -like '*|second@example.org|AvailabilityOnly') 'menu 6 then 10 regression'
    Write-Host "$($testState.Passed) checks passed"
} finally { $dir.Delete($true) }

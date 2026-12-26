#requires -Version 5.1
<#
.SYNOPSIS
Compare local BitLocker recovery protector IDs with AD DS or Entra metadata.
.DESCRIPTION
Run elevated on Windows with the BitLocker module. Read-only unless an
explicit target and protector are selected. No password is exported.
AD needs RSAT ActiveDirectory and delegated visibility of recovery objects.
Entra needs an existing Graph session, BitlockerKey.ReadBasic.All, a supported
role or device ownership, and Microsoft.Graph.Identity.SignIns.
.PARAMETER CheckAD
Read recovery GUIDs below the local AD computer account.
.PARAMETER CheckEntra
Read recovery key metadata for the joined device in the current Graph tenant.
.PARAMETER BackupMissing
Request backup of one unmatched local protector to AD or Entra.
.PARAMETER ProtectorId
Exact recovery password protector GUID to back up.
.PARAMETER ReportDirectory
Existing protected folder for unique HTML and CSV reports. Omit for objects only.
.EXAMPLE
.\Test-BitLockerRecoveryBackup.ps1 -CheckAD -CheckEntra
.EXAMPLE
.\Test-BitLockerRecoveryBackup.ps1 -CheckAD -BackupMissing AD -ProtectorId $id -WhatIf
.NOTES
An ID match does not prove recovery. NotFound may reflect restricted visibility.
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact='High')]
param(
    [switch]$CheckAD,
    [switch]$CheckEntra,
    [ValidateSet('AD','Entra')][string]$BackupMissing,
    [guid]$ProtectorId,
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Container })]
    [string]$ReportDirectory
)
$ErrorActionPreference = 'Stop'
if ($BackupMissing) {
    if ($ProtectorId -eq [guid]::Empty -or !$ProtectorId -or
        ($BackupMissing -eq 'AD' -and !$CheckAD) -or
        ($BackupMissing -eq 'Entra' -and !$CheckEntra)) {
        throw 'Specify a nonempty ProtectorId and enable the target check.'
    }
} elseif ($PSBoundParameters.ContainsKey('ProtectorId')) {
    throw 'ProtectorId requires BackupMissing.'
}

function Get-DirectoryIds {
    param([string]$Target)
    if ($Target -eq 'AD') {
        $computer = Get-ADComputer -Identity ($env:COMPUTERNAME + '$')
        if (!$computer.DistinguishedName) { throw 'Computer not resolved.' }
        $items = Get-ADObject -SearchBase $computer.DistinguishedName -SearchScope OneLevel -LDAPFilter '(objectClass=msFVE-RecoveryInformation)' -Properties msFVE-RecoveryGuid
        foreach ($item in $items) {
            $value = $item.'msFVE-RecoveryGuid'
            if ($null -eq $value) { throw 'Unreadable recovery GUID.' }
            [guid]$value
        }
    } else {
        $state = dsregcmd.exe /status
        if ($LASTEXITCODE -ne 0 -or !($state -match '^\s*AzureAdJoined\s*:\s*YES\s*$')) {
            throw 'Entra join not confirmed.'
        }
        $device = @($state -match '^\s*DeviceId\s*:' -replace '^.*?:\s*','')
        $tenant = @($state -match '^\s*TenantId\s*:' -replace '^.*?:\s*','')
        $context = Get-MgContext
        if ($device.Count -ne 1 -or $tenant.Count -ne 1 -or !$context.TenantId -or
            [guid]$tenant[0] -ne [guid]$context.TenantId) { throw 'Check Graph tenant.' }
        $deviceId = [guid]$device[0]
        if ($deviceId -eq [guid]::Empty) { throw 'Empty device ID.' }
        $keys = Get-MgInformationProtectionBitlockerRecoveryKey -Filter "deviceId eq '$deviceId'" -All -Headers @{'User-Agent'='KikeCorp-BitLockerAudit/1.0'}
        foreach ($entry in $keys) {
            if (!$entry.Id -or [guid]$entry.DeviceId -ne $deviceId) { throw 'Invalid key metadata.' }
            [guid]$entry.Id
        }
    }
}

function Read-Inventory {
    param([string]$Target)
    try {
        $ids = @(Get-DirectoryIds $Target)
        @{ Status='NotFound'; Ids=$ids }
    } catch {
        Write-Warning "$Target check failed. Verify modules, join, permissions and connectivity."
        @{ Status='Unknown'; Ids=@() }
    }
}

$checks = @{ AD=@{Status='NotChecked';Ids=@()}; Entra=@{Status='NotChecked';Ids=@()} }
if ($CheckAD) { $checks.AD = Read-Inventory AD }
if ($CheckEntra) { $checks.Entra = Read-Inventory Entra }
$volumes = @(Get-BitLockerVolume)
if (!$volumes.Count) { throw 'No volumes returned.' }
$rows = foreach ($volume in $volumes) {
    $protectors = @($volume.KeyProtector | Where-Object { $_.KeyProtectorType -eq 'RecoveryPassword' })
    $ids = foreach ($p in $protectors) {
        if (!$p.KeyProtectorId -or [guid]$p.KeyProtectorId -eq [guid]::Empty) { throw 'Invalid protector ID.' }
        [guid]$p.KeyProtectorId
    }
    if (!$protectors.Count) { $ids = @($null) }
    foreach ($id in $ids) {
        $status = @{}
        foreach ($target in 'AD','Entra') {
            $status[$target] = if (!$id) { 'NoProtector' }
                elseif ($checks[$target].Ids -contains $id) { 'Found' }
                else { $checks[$target].Status }
        }
        [pscustomobject]@{
            Computer=$env:COMPUTERNAME
            Volume=$volume.MountPoint
            Encryption=$volume.EncryptionPercentage
            Protection=[string]$volume.ProtectionStatus
            Lock=[string]$volume.LockStatus
            ProtectorId=$id
            AD=$status.AD
            Entra=$status.Entra
            Action='None'
        }
    }
}
if ($BackupMissing) {
    $selected = @($rows | Where-Object { $_.ProtectorId -eq $ProtectorId })
    if ($selected.Count -ne 1) { throw 'Expected exactly one matching local protector.' }
    $row = $selected[0]
    if ($row.$BackupMissing -ne 'NotFound' -or $row.Lock -ne 'Unlocked' -or
        $row.Volume -notmatch '^[A-Za-z]:$') { throw 'Backup refused. Check status and drive.' }
    $row.Action = 'Skipped'
    if ($PSCmdlet.ShouldProcess("$($row.Volume) $ProtectorId -> $BackupMissing",'Back up recovery protector')) {
        $arguments = @{MountPoint=$row.Volume; KeyProtectorId=$ProtectorId.ToString('B'); ErrorAction='Stop'}
        try {
            if ($BackupMissing -eq 'AD') { Backup-BitLockerKeyProtector @arguments | Out-Null }
            else { BackupToAAD-BitLockerKeyProtector @arguments | Out-Null }
        } catch { throw 'Backup failed. Verify the destination before retrying.' }
        $after = Read-Inventory $BackupMissing
        $row.Action = "Submitted-$BackupMissing"
        $row.$BackupMissing = if ($after.Ids -contains $ProtectorId) { 'Found' } else { 'Unconfirmed' }
    }
}
if ($ReportDirectory -and !$WhatIfPreference) {
    $base = Join-Path $ReportDirectory ('BitLocker-' + [guid]::NewGuid().ToString('N'))
    $rows | Export-Csv -LiteralPath "$base.csv" -NoTypeInformation -Encoding UTF8 -NoClobber
    $rows | ConvertTo-Html -Title 'BitLocker recovery inventory' -PreContent '<h1>BitLocker recovery inventory</h1><p>Metadata only. NotFound can indicate restricted visibility. Verify recovery separately.</p>' -Head '<style>body{font:15px sans-serif;color:#16344d}th,td{padding:8px;text-align:left}th{background:#16344d;color:white}tr:nth-child(even){background:#e5f4f4}</style>' |
        Out-File -LiteralPath "$base.html" -Encoding utf8 -NoClobber
}
$rows

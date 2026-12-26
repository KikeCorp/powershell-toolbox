#requires -Version 5.1
# Run in a fresh process. All provider commands are replaced by local fixtures.
$ErrorActionPreference = 'Stop'
$tool = Join-Path (Split-Path $PSScriptRoot) 'Test-BitLockerRecoveryBackup.ps1'
$fixtureId = [guid]::NewGuid()
$other = [guid]::NewGuid()
$tenantId = [guid]::NewGuid()
$machineId = [guid]::NewGuid()
$fixture = @{ AD=$false; Entra=$false; Writes=0; Denied=$false; Joined=$true; Locked=$false }
function Get-BitLockerVolume {
    [pscustomobject]@{ MountPoint='C:'; EncryptionPercentage=100; ProtectionStatus='On'
        LockStatus=$(if ($fixture.Locked) { 'Locked' } else { 'Unlocked' })
        KeyProtector=@(
            @{ KeyProtectorType='Tpm' }
            @{ KeyProtectorType='RecoveryPassword'; KeyProtectorId=$fixtureId.ToString('B'); RecoveryPassword='DO_NOT_EXPORT' }
            @{ KeyProtectorType='RecoveryPassword'; KeyProtectorId=$other }
        )
    }
    [pscustomobject]@{ MountPoint='D:'; EncryptionPercentage=0; ProtectionStatus='Off'; KeyProtector=@() }
}
function Get-ADComputer { @{DistinguishedName='CN=Workstation,DC=example'} }
function Get-ADObject {
    if ($fixture.Denied) { throw 'Denied' }
    if ($fixture.AD) { @{'msFVE-RecoveryGuid'=$fixtureId.ToByteArray()} }
}
function dsregcmd.exe {
    $global:LASTEXITCODE=0
    if ($fixture.Joined) { ' AzureAdJoined : YES' }
    " DeviceId : $machineId"
    " TenantId : $tenantId"
}
function Get-MgContext { @{TenantId=$tenantId} }
function Get-MgInformationProtectionBitlockerRecoveryKey {
    param($Filter,[switch]$All,$Headers)
    if (!$All -or $Filter -ne "deviceId eq '$machineId'" -or !$Headers['User-Agent']) { throw 'Bad query' }
    if ($fixture.Entra) { @{Id=$fixtureId;DeviceId=$machineId} }
}
function Backup-BitLockerKeyProtector { $fixture.Writes++; $fixture.AD=$true; 'DO_NOT_EXPORT' }
function BackupToAAD-BitLockerKeyProtector { $fixture.Writes++; $fixture.Entra=$true; 'DO_NOT_EXPORT' }
function Assert-Result($Condition,$Label) {
    if (!$Condition) { throw "Failed: $Label" }
    Write-Host "PASS $Label"
}
function Assert-Refused($Parameters) {
    $failed=$false
    try { & $tool @Parameters -Confirm:$false | Out-Null } catch { $failed=$true }
    Assert-Result $failed 'refused unsafe request'
}
$dir = New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString()))
try {
    $rows = @(& $tool -ReportDirectory $dir.FullName)
    Assert-Result ($rows.Count -eq 3 -and $rows[2].AD -eq 'NoProtector' -and $rows[0].AD -eq 'NotChecked') 'local audit'
    $reports = @(Get-ChildItem -LiteralPath $dir.FullName)
    Assert-Result ($reports.Count -eq 2 -and !(Select-String -Path $reports.FullName -Pattern 'DO_NOT_EXPORT')) 'sanitized reports'
    $options = @{CheckAD=$true;BackupMissing='AD';ProtectorId=$fixtureId}
    $rows = & $tool @options -WhatIf -ReportDirectory $dir.FullName
    Assert-Result ($fixture.Writes -eq 0 -and $rows[0].Action -eq 'Skipped' -and @(Get-ChildItem $dir.FullName).Count -eq 2) 'simulation'
    $fixture.Denied=$true
    Assert-Refused $options
    $fixture.Denied=$false
    $fixture.Locked=$true
    Assert-Refused $options
    $fixture.Locked=$false
    $rows = & $tool @options -Confirm:$false
    Assert-Result ($rows[0].AD -eq 'Found' -and $rows[1].AD -eq 'NotFound' -and $fixture.Writes -eq 1) 'AD readback and ID selection'
    Assert-Refused $options
    $options = @{CheckEntra=$true;BackupMissing='Entra';ProtectorId=$fixtureId}
    $fixture.Joined=$false
    Assert-Refused $options
    $fixture.Joined=$true
    $rows = & $tool @options -CheckAD -Confirm:$false
    Assert-Result ($rows[0].Entra -eq 'Found' -and $rows[0].AD -eq 'Found' -and $fixture.Writes -eq 2) 'hybrid readback'
    Assert-Result (!(($rows | ConvertTo-Json) -match 'DO_NOT_EXPORT')) 'sanitized output'
} finally {
    Remove-Item -LiteralPath $dir.FullName -Recurse -Force
}

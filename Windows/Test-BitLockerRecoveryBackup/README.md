# Test-BitLockerRecoveryBackup

Audit the current Windows computer. Each recovery password protector gets its own row. Volumes with no visible recovery password protector also appear. The script never requests directory passwords or dumps local protector objects.

## Requirements

- Elevated Windows PowerShell 5.1 with the Windows BitLocker module. Use a disposable workstation for validation. PowerShell 7 on Linux is suitable only for fixture tests.
- AD DS check requires a domain member, connectivity, RSAT ActiveDirectory, visibility of the computer and its recovery child objects and read access to msFVE-RecoveryGuid. Do not grant recovery password access for inventory. Backup also requires the computer to be allowed to escrow information in AD DS.
- Entra check requires a joined or hybrid joined device, dsregcmd.exe, Microsoft.Graph.Authentication and Microsoft.Graph.Identity.SignIns. Connect in the joined tenant with delegated BitlockerKey.ReadBasic.All, consent and device ownership or a supported role. The Graph session reads metadata. Windows performs backup using the device context.
- Confirm the organization permits backup to the selected destination. A local admin account alone does not grant remote access.

## Audit

Run from this directory. The default has no remote dependencies.

~~~powershell
.\Test-BitLockerRecoveryBackup.ps1
.\Test-BitLockerRecoveryBackup.ps1 -CheckAD
Connect-MgGraph -Scopes 'BitlockerKey.ReadBasic.All' -ContextScope Process
$report = .\Test-BitLockerRecoveryBackup.ps1 -CheckEntra -ReportDirectory C:\Audit
$report | Format-Table
~~~

Use an existing restricted folder for CSV and HTML. These files contain sensitive device identifiers. Apply retention and access controls. No files are created with -WhatIf. Omit ReportDirectory for object output only. Use both checks on hybrid devices when required.

## Interpretation

- Found means the exact GUID was visible for this computer. It does not prove unlock or password retrieval.
- NotFound means no match was visible. Check permissions, directory replication and device identity before considering backup. Security trimming may hide objects without an error.
- Unknown means the query failed or identity could not be verified. NotChecked means that destination was omitted.
- NoProtector means no recovery password protector was returned. Check volume lock, encryption and protection separately.
- Submitted records a backup request. Unconfirmed means immediate readback failed to confirm it. Repeat the audit after replication before retrying.
- Missing local inventory, unsafe backup requests, backup failures and report write failures terminate the script. Remote read errors return Unknown and a warning. A report failure after backup does not undo the operation.

## Optional backup

After independently confirming the discrepancy, select exactly one full GUID from the audit. Review the simulation before removing -WhatIf. The real operation prompts by default and can create a persistent directory record.

~~~powershell
$id = [guid](Read-Host 'Full recovery protector ID')
.\Test-BitLockerRecoveryBackup.ps1 -CheckEntra -BackupMissing Entra -ProtectorId $id -WhatIf
Disconnect-MgGraph
~~~

For AD use -CheckAD -BackupMissing AD with the same ID and simulation switches. Only unlocked drive letters are eligible. No automatic creation, rotation, deletion or decryption. Removable media and cross-domain administration are outside the validated scope.

## Validation

Run in a fresh process with no live connections.

~~~powershell
pwsh -NoProfile -File ./tests/Run-Tests.ps1
~~~

The standalone tests stub all providers. Before deployment, run the same suite in Windows PowerShell 5.1. On disposable AD, Entra and hybrid machines, verify GUID byte ordering, joined tenant detection, SDK headers and paging, limited visibility, a suspended volume, an intentionally absent backup, successful readback after replication and actual recovery via an authorized operator. Check that logs and exports contain no secret. Never force recovery on a production device for this test.

## References

- [Recovery overview](https://learn.microsoft.com/en-us/windows/security/operating-system-security/data-protection/bitlocker/recovery-overview)
- [Graph metadata and delegated roles](https://learn.microsoft.com/en-us/graph/api/bitlocker-list-recoverykeys?view=graph-rest-1.0)
- [AD DS backup](https://learn.microsoft.com/en-us/powershell/module/bitlocker/backup-bitlockerkeyprotector)
- [Entra backup](https://learn.microsoft.com/en-us/powershell/module/bitlocker/backuptoaad-bitlockerkeyprotector)

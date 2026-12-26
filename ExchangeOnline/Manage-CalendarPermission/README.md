# Manage-CalendarPermission

Use the French menu or explicit parameters to inspect a primary calendar, export access control entries or perform individual and CSV-driven changes in Exchange Online. Version 1.0.0-rc.1.

## Prerequisites and scope

- PowerShell 7.4 or newer with a compatible supported ExchangeOnlineManagement module. Use a fresh interactive session connected to the correct tenant. The script does not install modules, store credentials or open connections.
- Exchange RBAC must allow Get-EXOMailbox, Get-EXOMailboxFolderStatistics and Get-EXOMailboxFolderPermission in the intended scope. Grant only the required Add-, Set- or Remove-MailboxFolderPermission operations for changes. Verify role assignments and recipient scope in the tenant before use. No Graph permission is requested.
- Target an existing user or shared mailbox by its primary SMTP address. Changes accept only an internal user mailbox as beneficiary. Simple ASCII addresses only. Aliases, groups, guests, resources, secondary calendars, delegation and private item controls are outside the write scope.
- Protect CSV files as organizational data. Reports contain identities and folder names. Store them in a restricted directory. Cells starting with spreadsheet formula markers are escaped. A report is not an import file or a rollback plan.

## Start with an audit

~~~powershell
Connect-ExchangeOnline
Get-ConnectionInformation | Select-Object UserPrincipalName, TenantID, State
.\Manage-CalendarPermission.ps1
.\Manage-CalendarPermission.ps1 -Mailbox alice@example.org
.\Manage-CalendarPermission.ps1 -Action Get -Mailbox alice@example.org -User marc@example.org
.\Manage-CalendarPermission.ps1 -Action Audit -Mailbox alice@example.org,sara@example.org
.\Manage-CalendarPermission.ps1 -Action Export -Mailbox alice@example.org -OutputPath ./baseline.csv
~~~

Menu choices 1 to 8 cover Get, Add, Set, Remove, Export, Import, Audit and Exit. For menu-wide simulation use -Action Menu -WhatIf. Explicit parameters are preferable for repeatable operations. OutputPath must refer to a new CSV. WhatIf suppresses report creation. Inventory may include Default, Anonymous or groups. It does not calculate effective access through other permissions or group memberships.

## Changes

~~~powershell
$pair = @{ Mailbox = 'alice@example.org'; User = 'marc@example.org' }
.\Manage-CalendarPermission.ps1 @pair -Action Add -AccessRights Reviewer -WhatIf
.\Manage-CalendarPermission.ps1 @pair -Action Set -AccessRights LimitedDetails -WhatIf
.\Manage-CalendarPermission.ps1 @pair -Action Remove -WhatIf
~~~

The commands illustrate separate starting states. Remove -WhatIf only after review. Each write prompts by default. An Add never becomes a Set. The server checks uniqueness during a real Add. WhatIf for Add validates mailbox and calendar resolution only and cannot predict an existing entry error. Set and Remove require a successful targeted read. Entries with nonempty delegation flags other than None or a missing flags property require manual review. The script never sets SendNotificationToUser, SharingPermissionFlags or ResetDelegateUserCollection.

Supported roles in historical menu order are Author, Contributor, Editor, None, NonEditingAuthor, Owner, PublishingEditor, PublishingAuthor, Reviewer, AvailabilityOnly and LimitedDetails. None is an explicit entry. Remove deletes that principal's entry. Neither operation guarantees the absence of other access.

## CSV

Use UTF-8, semicolons and exactly one of the following header formats. The historical three fields are treated as Add only.

~~~text
Mailbox;User;Right
alice@example.org;marc@example.org;AvailabilityOnly
~~~

For mixed operations see [examples/changes.csv](./examples/changes.csv). Leave Right empty for Remove, retaining the final delimiter.

~~~powershell
.\Manage-CalendarPermission.ps1 -Action Import -InputPath ./examples/changes.csv -WhatIf
Disconnect-ExchangeOnline -Confirm:$false
~~~

Validate on a copy with real pilot identities. Add -OutputPath ./results.csv for a real run. The whole file is checked for syntax, roles, addresses and duplicate mailbox/user pairs before any change. Directory and ACL checks run sequentially. There is no transaction or retry. Earlier successful changes persist if a later row fails. Do not replay a whole file blindly.

## Results and limitations

- Read, Unchanged, Declined and Simulated indicate no write for that row. Before is NotChecked for Add.
- Verified reflects an immediate readback. Add and Set compare the role. Remove checks disappearance of a unique principal label and a one-entry decrease in the full ACL. A duplicate display label blocks removal. Concurrent edits or stale data can affect readback.
- Unconfirmed or FailedCheckState stops changes and raises an error after returning partial results and attempting the requested output. Check the actual state before retrying. ReadFailed records a failed inventory source and the audit continues before signaling failure. A failed report write cannot reverse changes.
- Use this tool with a single operator and a pilot first. Compare folder identity, flags, notifications, delegated meetings, ACLs and Outlook behavior independently before rollout. An empty SharingPermissionFlags value is interpreted as no flags reported.

## Tests and history

Run the offline suite in a fresh process without a tenant session.

~~~powershell
pwsh -NoProfile -File ./tests/Run-Tests.ps1
~~~

The suite stubs Exchange cmdlets and exercises the real menu, file parser and reports. Live Exchange Online behavior remains to be validated.

The [2016 source snapshot](./history/ManageCalendarPermission.ps1.txt) is historical text only. **Do not run it.** Its choice 10 can reuse a previous role, including Owner. The header mentions CSV but that version does not implement it.

## Microsoft references

- [Calendar folder statistics](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-exomailboxfolderstatistics)
- [Read permissions](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-exomailboxfolderpermission)
- [Roles and Add](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/add-mailboxfolderpermission)
- [Set and delegation behavior](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/set-mailboxfolderpermission)
- [Remove](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/remove-mailboxfolderpermission)

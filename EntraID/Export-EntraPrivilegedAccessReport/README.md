# Export-EntraPrivilegedAccessReport

**1.0.0** · Read-only Microsoft Graph v1.0 snapshot of Microsoft Entra directory roles in the Global cloud. Eight semicolon-delimited UTF-8 BOM CSVs and a standalone French HTML report. No Azure resource RBAC, application consent grants, workload roles, PIM for Groups eligibility or activation history.

## Prerequisites

Target Windows PowerShell 5.1 (.NET Framework 4.7.2 or newer and updated PowerShellGet) or PowerShell 7 with a compatible Microsoft.Graph.Authentication module. Keep Report.html next to the script. Supply the expected tenant GUID from an independent source. Create an access-controlled folder beforehand. Reports include privileged identities and directory IDs. Restrict access and retention and never commit real reports.

| Collection | Graph permissions in delegated or application mode |
| --- | --- |
| Role definitions and active assignments | RoleManagement.Read.Directory |
| -IncludePim | The same permission covers both schedule instance endpoints. Verify PIM licensing and access. |
| -ExpandGroups | Add GroupMember.Read.All for direct members. Hidden memberships also require Member.Read.Hidden and appropriate access. |
| -CheckUsers | Add User.Read.All for userType, userPrincipalName and accountEnabled. |

Obtain administrator consent. Delegated calls also need supported directory permissions. Global Reader is one documented role common to the role and schedule reads. Prefer a suitable narrower custom role where available. PIM requires Microsoft Entra ID P2 or Microsoft Entra ID Governance. No write permission is requested. Restricted objects may expose only their ID and type.

## Interactive use

~~~powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
$tenantId = [guid](Read-Host 'Expected tenant GUID')
Connect-MgGraph -TenantId $tenantId -Scopes 'RoleManagement.Read.Directory' -ContextScope Process
try {
    .\Export-EntraPrivilegedAccessReport.ps1 -TenantId $tenantId -OutputDirectory C:\Audit
} finally {
    Disconnect-MgGraph | Out-Null
}
~~~

For an extended review in a new process, select the options you need.

~~~powershell
$tenantId = [guid](Read-Host 'Expected tenant GUID')
$scopes = 'RoleManagement.Read.Directory','GroupMember.Read.All','User.Read.All'
Connect-MgGraph -TenantId $tenantId -Scopes $scopes -ContextScope Process
try {
    .\Export-EntraPrivilegedAccessReport.ps1 -TenantId $tenantId -OutputDirectory C:\Audit -CheckUsers -ExpandGroups -IncludePim
} finally {
    Disconnect-MgGraph | Out-Null
}
~~~

## Scheduled use

Grant only the required application permissions to a dedicated app registration. Restrict private key access to the scheduled identity. Set the following non-secret configuration values outside the script. Run from the script folder. Monitor nonzero exits and CSV 08.

~~~powershell
$tenantId = [guid]$env:ENTRA_TENANT_ID
$appId = [guid]$env:ENTRA_CLIENT_ID
Connect-MgGraph -TenantId $tenantId -ClientId $appId -CertificateThumbprint $env:ENTRA_CERT_THUMBPRINT -ContextScope Process -ErrorAction Stop
try {
    .\Export-EntraPrivilegedAccessReport.ps1 -TenantId $tenantId -OutputDirectory C:\Audit -ErrorAction Stop
} finally {
    Disconnect-MgGraph | Out-Null
}
~~~

## Interpretation

| CSV | Grain and limits |
| --- | --- |
| 01-RoleDefinitions | One role definition. Includes custom definitions. |
| 02-ActiveAssignments | One assignment. Join its ID to roleAssignmentOriginId and verify principal, role and both scopes. Without a trusted match duration stays unknown. |
| 03-EligibleAssignments | One role eligibility instance when requested. An empty file alone does not establish absence of eligibility. |
| 04-GroupAssignments | One assignment and current direct member or a status row. No recursive traversal. Graph v1.0 may omit service principals from group members. |
| 05-PrivilegedUsers | One observed user. Counts paths separately for active and eligible assignments. Labels are deduplicated and omit scopes. Use 02 through 04 to verify scope and overlapping paths. |
| 06-ServicePrincipals | One observed role link per service principal, not OAuth permissions. |
| 07-Review | Disabled users, guests, unbounded assignments, unmatched schedules and coverage notes. Investigate before taking action. |
| 08-CollectionErrors | Collection gaps. A partial report is written and the script throws by default. A failed group enumeration discards that group's partial member list. |

NotCollected means the option was omitted. Unknown means the value could not be established. NoExpiry requires an explicit null end date. Times are UTC. A snapshot can change between requests. Group membership is current, not a reconstruction of past access. Active and eligible counts must never be added as unique users. An account state does not establish effective access.

HTML filtering and sorting cover the first 1000 rows per view by default. Change -PreviewRows from 1 to 10000. CSVs include all collected rows and prefix potential spreadsheet formulas with an apostrophe. Retry handling is bounded for 429, 502, 503 and 504. Review failed runs before retrying.

## Troubleshooting partial reports

If an assigned role is absent from the catalog, the script requests its definition once by ID. A successful response must contain the same ID and a display name. CSV 01 includes recovered roles and CSV 07 records RoleResolvedById. Unresolved IDs stay visible on every assignment, with one Roles issue per missing ID in CSV 08. Do not equate role definition IDs with similarly named roles.

For Members issues, Unknown means that direct membership could not be enumerated. NoMembersReturned means Graph returned an empty list. Review the HTTP status and Graph error code in Reason when available. A 403 warrants checking consent, the delegated role and group visibility. A 404 requires checking the referenced object and its visibility in the same tenant. Neither proves deletion. Do not grant additional access solely because a report is partial. Share only aggregated Stage and Reason values for troubleshooting.

The HTML summary groups active assignment rows by role ID and principal type across the entire collection, independent of PreviewRows. A group counts once per assignment regardless of its membership. Distinct users and PIM eligibility are separate measures.

PowerShellVersion records the runtime. CollectionErrors counts all CSV 08 rows, including UnresolvedSupportGroups. OtherErrors counts the remaining issues. Amber indicates unresolved support groups and red indicates other failures. Both can occur together. Always inspect Partial and CSV 08.

## Microsoft 365 support groups

Microsoft documents cross-tenant group assignments during [support case handling](https://learn.microsoft.com/en-us/microsoft-365/admin/support-diagnostic-information-collection?view=o365-worldwide). A group name or a 404 alone cannot establish the origin or legitimacy of an assignment.

With -ExpandGroups, a membership HTTP 404 triggers a read of the group ID. Only a second 404 on an assignment with the resolved Microsoft 365 Support Engineer role ID qualifies for SupportGroupUnresolved in CSV 04. Check CSV 07, SupportMembers in CSV 08, support cases and Entra audit events. The assignment remains visible and the member count is unknown.

After review, -AllowUnresolvedSupportGroups lets a scheduled run return with a warning only when these are the sole gaps. The report remains PARTIEL and Partial is true. Always inspect CollectionErrors and UnresolvedSupportGroups. Other errors still throw, including a 403, a locally readable group with missing members or another role on the same inaccessible group. This option grants no permissions and performs no writes.

## Validation

~~~powershell
pwsh -NoProfile -File ./tests/Run-Tests.ps1
powershell.exe -NoProfile -File ./tests/Run-Tests.ps1
~~~

Version 1.0.0 retains RC4 collection and reporting logic. All 50 offline checks passed on PowerShell 7.4.19 with simulated Graph responses. Chromium checks covered all eight views, the role summary and coverage warnings.

A live delegated RC4 run on PowerShell 7.7.1 with -ExpandGroups and -CheckUsers produced eight CSV files byte-identical to the previous RC3 run. HTML totals matched the exports. Three unresolved support groups left the report partial with no other collection errors. PIM was disabled for the run.

Verify Windows PowerShell 5.1, live PIM schedules, locally readable role groups, certificate authentication and large directories before relying on these scenarios. Compare against the Entra admin center for the same scope and time.

## Microsoft references

- [Get a role definition by ID](https://learn.microsoft.com/en-us/graph/api/unifiedroledefinition-get?view=graph-rest-1.0)
- [Role definitions](https://learn.microsoft.com/en-us/graph/api/rbacapplication-list-roledefinitions?view=graph-rest-1.0)
- [Role assignments](https://learn.microsoft.com/en-us/graph/api/rbacapplication-list-roleassignments?view=graph-rest-1.0)
- [Assignment instances](https://learn.microsoft.com/en-us/graph/api/rbacapplication-list-roleassignmentscheduleinstances?view=graph-rest-1.0)
- [Eligibility instances](https://learn.microsoft.com/en-us/graph/api/rbacapplication-list-roleeligibilityscheduleinstances?view=graph-rest-1.0)
- [Group members and known limitations](https://learn.microsoft.com/en-us/graph/api/group-list-members?view=graph-rest-1.0)
- [PIM requirements](https://learn.microsoft.com/en-us/entra/id-governance/privileged-identity-management/pim-getting-started)

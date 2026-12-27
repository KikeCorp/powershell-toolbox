# Microsoft 365 license inventory

**1.0.0** · Read-only Microsoft Graph v1.0 inventory with eight UTF-8 BOM, semicolon-delimited CSV files and a self-contained French HTML report. No tenant write operations or telemetry.

## Prepare a connection

Use Windows PowerShell 5.1 or PowerShell 7 with a compatible Microsoft.Graph.Authentication release. Windows PowerShell requires .NET Framework 4.7.2 or newer and an updated PowerShellGet. If Connect-MgGraph is missing, run the following in the host used for the audit.

~~~powershell
Install-Module -Name Microsoft.Graph.Authentication -Scope CurrentUser
Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
Get-Command Connect-MgGraph
~~~

See [Microsoft Graph PowerShell installation](https://learn.microsoft.com/en-us/powershell/microsoftgraph/installation).

 Only the public Global environment is supported. Run from a trusted copy with Report.html beside the script. Supply the expected directory GUID independently and an existing access-controlled output directory. Reports contain identities, group IDs and license data. Restrict access, retention and sharing.

| Collection | Graph permissions | Additional requirements |
| --- | --- | --- |
| Users and subscribed SKUs | User.Read.All and LicenseAssignment.Read.All | Admin consent. For delegated use, check supported directory roles, for example Directory Readers or an appropriate custom role. |
| Group names | GroupMember.Read.All in addition | Optional -ResolveGroups. One read per distinct group ID, including failed lookups. |
| User licenseDetails | LicenseAssignment.Read.All | Optional -IncludeLicenseDetails, delegated only. Requires a supported role or microsoft.directory/users/licenseDetails/read. |

This tool uses Invoke-MgGraphRequest rather than requiring the full SDK. It does not configure group licensing. Verify licensing entitlements separately before changing group assignments.

~~~powershell
$tenant = [guid](Read-Host 'Expected tenant ID')
Connect-MgGraph -TenantId $tenant -ContextScope Process -Scopes 'User.Read.All','LicenseAssignment.Read.All'
try {
    .\Export-M365LicenseReport.ps1 -TenantId $tenant -OutputDirectory C:\Audit
} finally {
    Disconnect-MgGraph | Out-Null
}
~~~

For a delegated detailed report, add GroupMember.Read.All to the scopes if resolving names. A details request is made per licensed user, so assess the tenant size first.

~~~powershell
.\Export-M365LicenseReport.ps1 -TenantId $tenant -OutputDirectory C:\Audit -ResolveGroups -IncludeLicenseDetails -CapacityThreshold 90 -PreviewRows 1000
~~~

For an application with consented application permissions, use a certificate whose private key is accessible only to the scheduled identity. The thumbprint example uses the Windows certificate store.

~~~powershell
Connect-MgGraph -ClientId $clientId -TenantId $tenant -CertificateThumbprint $thumbprint -ContextScope Process
try {
    .\Export-M365LicenseReport.ps1 -TenantId $tenant -OutputDirectory C:\Audit
} finally {
    Disconnect-MgGraph | Out-Null
}
~~~

## Read the results

Each run creates a unique folder. Review 08 first. HTML search, column filters, pagination and sorting operate only on the first PreviewRows records per view (1–10000, default 1000). The counters use all collected data. CSV rows are streamed without that limit. Potential spreadsheet formula prefixes in strings are escaped.

| File | One row per | Interpretation |
| --- | --- | --- |
| 01-TenantLicenses | Subscribed SKU | Balance = enabled minus consumed for user SKUs. Warning, suspended and locked out units are separate. A negative balance is preserved. No percentage for zero capacity. Plan totals count user-SKU-plan combinations. DisabledPlans is configuration and can overlap provisioning states. |
| 02-Users | Returned user | Includes guests, disabled accounts and unlicensed users. Unknown data is not zero. |
| 03-UserLicenses | User and assigned SKU | A SKU counts once, regardless of direct and group sources. SourceCount includes failed states. |
| 04-LicenseAssignments | Assignment state | A null assignedByGroup means direct. Missing properties are not assumed to be direct. Source disabled plan IDs are kept separately. |
| 05-ServicePlans | User, assigned SKU and user-scoped catalog plan | DisabledInAssignedLicense describes configuration. ProvisioningStatus is NotCollected by default or Unknown when requested but unavailable. No usage data or effective access verdict. |
| 06-AssignmentErrors | Failed or partially failed assignment | Includes Error, ActiveWithError and explicit error codes even without an assigned SKU. |
| 07-Review | Review item | Disabled licensed accounts, multiple sources, missing states, capacity threshold, SKU status, individual plan errors when collected. No billing or removal recommendation. |
| 08-CollectionErrors | Collection gap | Directory, group, SKU, page or detail issues. Inspect the affected object or stage. |

No atomic snapshot is available. Changes can occur between pages. The script follows nextLink within the public Graph v1.0 endpoint. In addition to SDK behavior it retries surfaced 429, 502, 503 and 504 responses up to twice, honoring exposed Retry-After or using exponential delays. Delays over five minutes stop that request. Page failures stop the affected enumeration. Other sources may still return useful data. A partial report is flagged and followed by a terminating error. Local I/O or unexpected fatal errors may leave incomplete files without HTML. Do not treat those files as a complete audit.

The offline [product mapping](https://learn.microsoft.com/en-us/entra/identity/users/licensing-service-plan-reference) is intentionally limited. Unmapped IDs retain the SKU code. OfferType (Free, Commercial or Unknown) is indicative only and does not establish billing. Assignment timestamps use ISO 8601 UTC when available.

Review SuspendedUnits independently of SKU status. OverCapacity takes precedence over informational entries for known free products (FreeCapacityInfo) and fully used single seats (SingleSeatInfo). Other threshold hits use Capacity.

## Validation

~~~powershell
pwsh -NoProfile -File ./tests/Run-Tests.ps1
powershell.exe -NoProfile -File ./tests/Run-Tests.ps1
~~~

Version 1.0.0 retains the RC2 collection and export logic. All 41 offline checks passed on PowerShell 7.4.19 with simulated Graph responses and a check for discoverable script help.

Two delegated RC2 runs on the same small tenant using Windows PowerShell 5.1 and PowerShell 7 produced eight byte-identical CSV files. The HTML reports contained equivalent data apart from the run timestamp. All assignments were direct, so enabling ResolveGroups did not exercise a live group lookup.

Before scheduling, validate certificate authentication, group assignments, restricted permissions, large directories, throttling and known provisioning errors in your environment. Compare a sample with the Microsoft 365 admin center and monitor partial runs.

## Microsoft references

- [List users](https://learn.microsoft.com/en-us/graph/api/user-list?view=graph-rest-1.0)
- [List subscribed SKUs](https://learn.microsoft.com/en-us/graph/api/subscribedsku-list?view=graph-rest-1.0)
- [Assignment state](https://learn.microsoft.com/en-us/graph/api/resources/licenseassignmentstate?view=graph-rest-1.0)
- [License details and supported roles](https://learn.microsoft.com/en-us/graph/api/user-list-licensedetails?view=graph-rest-1.0)
- [Group metadata](https://learn.microsoft.com/en-us/graph/api/group-get?view=graph-rest-1.0)
- [Throttling](https://learn.microsoft.com/en-us/graph/throttling)

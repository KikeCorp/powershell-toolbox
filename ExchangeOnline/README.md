# Exchange Online

PowerShell scripts for Exchange Online administration and reporting.

## Scripts available

### [Export-EXOMailboxActivity](./Export-EXOMailboxActivity/)

Export the last recorded access, size and item count for primary mailboxes to CSV and HTML. Requires a connected Exchange Online session. See the [README](./Export-EXOMailboxActivity/README.md), [changelog](./Export-EXOMailboxActivity/CHANGELOG.md) and [offline tests](./Export-EXOMailboxActivity/tests/).

### [Export-EXOMessageTrace](./Export-EXOMessageTrace/)

Export filtered Exchange Online V2 traces and optional events to CSV and a French HTML report. Requires ExchangeOnlineManagement 3.7.0 or later and the appropriate Exchange RBAC permissions. See the [README](./Export-EXOMessageTrace/README.md), [changelog](./Export-EXOMessageTrace/CHANGELOG.md) and [offline tests](./Export-EXOMessageTrace/tests/).
### [Manage-CalendarPermission](./Manage-CalendarPermission/)

Audit and export primary calendar permissions or manage individual entries using a French menu and CSV plans. Requires PowerShell 7.4+, ExchangeOnlineManagement and scoped Exchange permissions. Review [usage and pilot requirements](./Manage-CalendarPermission/README.md) before changes.

### [Get-ExchangeMailboxInventory.ps1](./Get-ExchangeMailboxInventory.ps1)

Retrieves mailbox information from Exchange Online and exports the inventory to a CSV file.

#### Requirements

- PowerShell 7 or later.
- ExchangeOnlineManagement module.
- Active Exchange Online connection.

#### Usage

Connect to Exchange Online:

```powershell
Connect-ExchangeOnline
```

Run the script:

```powershell
.\Get-ExchangeMailboxInventory.ps1
```

Specify an output file:

```powershell
.\Get-ExchangeMailboxInventory.ps1 -OutputPath "C:\Reports\Mailboxes.csv"
```

#### Output

A CSV file containing:

- DisplayName
- UserPrincipalName
- PrimarySmtpAddress
- RecipientTypeDetails

### [Audit-EmailAuthentication](./Audit-EmailAuthentication/)

Read-only inventory of accepted domains, SPF, DKIM and direct DMARC DNS records, including DKIM key sizes and expected rotation state. Generates an HTML dashboard and two CSV files.

- **Version:** `1.0.0-rc.1`
- **Requirements:** Windows PowerShell 5.1 or PowerShell 7 on Windows, DnsClient and an authenticated Exchange Online session with appropriate read permissions.
- **Validation:** 37 offline assertions passed; pilot audit completed on 8 December 2026 (three custom domains, six DNS RSA key sizes matching tenant declarations, three pending rotations).
- **Documentation:** [README](./Audit-EmailAuthentication/README.md) · [Changelog](./Audit-EmailAuthentication/CHANGELOG.md) · [Regression tests](./Audit-EmailAuthentication/tests/)

```powershell
Connect-ExchangeOnline
Set-Location .\Audit-EmailAuthentication
.\Audit-EmailAuthentication.ps1
```

This tool does not modify Exchange Online or DNS settings and does not certify message authentication or compliance.

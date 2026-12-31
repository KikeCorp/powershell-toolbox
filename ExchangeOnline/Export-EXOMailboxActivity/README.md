# Export-EXOMailboxActivity

**1.0.0** · Read-only Exchange Online report of the last recorded mailbox access, item count and total size. The timestamp does not identify the person or application that accessed a mailbox.

## Prerequisites and access

Use Windows PowerShell 5.1 or PowerShell 7 with a compatible ExchangeOnlineManagement module. Connect to the intended tenant with Exchange RBAC access to Get-EXOMailbox and Get-EXOMailboxStatistics. The script reuses your session and leaves it open.

## Usage

From the tool directory, start with up to five mailboxes.

```powershell
Connect-ExchangeOnline
Get-Help .\Export-EXOMailboxActivity.ps1 -Full
$report = .\Export-EXOMailboxActivity.ps1 -ResultSize 5
$report
Import-Csv -LiteralPath (Join-Path $report.ReportDirectory 'Mailboxes.csv') -Delimiter ';' |
    Group-Object Status | Select-Object Name, Count
```

For all visible user, shared, room and equipment mailboxes, omit `-ResultSize` and use `-All`. Archives are excluded. Allow one statistics request per mailbox.

```powershell
$report = .\Export-EXOMailboxActivity.ps1 -All -ThresholdDays 90 -OutputPath .\Reports
Disconnect-ExchangeOnline -Confirm:$false
```

## Output and interpretation

Each run creates an EXO-yyyyMMdd-HHmmss-fff directory under OutputPath (default `.\Reports`). Keep the UTF-8 semicolon-delimited Mailboxes.csv and self-contained Report.html private. Both include mailbox addresses and may contain service error details. The returned object includes ReportDirectory, Mailboxes and Summary.

| Status | Meaning |
| --- | --- |
| Recent | Fewer than the configured number of full 24-hour periods have elapsed. |
| AtOrOverThreshold | At least the configured number of days have elapsed (default 90). |
| NoDate | LastLogonTime exists but is empty. |
| UnknownTimeZone | The timestamp lacks time zone information. |
| FutureDate | The timestamp is ahead of the collection clock. |
| Error | Inspect ErrorMessage for a retrieval or parsing failure. |

The initial inventory must succeed and return at least one mailbox. Individual errors do not stop the remaining requests. Review exceptions before drawing conclusions. A missing timestamp does not establish inactivity.

## Validation

Run the [offline tests](./tests/Run-Tests.ps1) without an Exchange connection.

```powershell
pwsh -NoProfile -File ./tests/Run-Tests.ps1
```

A live pilot of the release candidate covered four mailboxes with recent UTC timestamps. The CSV and HTML values matched. Threshold boundaries, missing dates and errors were tested offline. See the [changelog](./CHANGELOG.md).

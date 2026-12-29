# Export-EXOMessageTrace

**1.0.0** · Read-only Exchange Online V2 trace export for a targeted investigation. No connection management, mailbox changes or external assets.

## Prerequisites and access

Use Windows PowerShell 5.1 or PowerShell 7 with a compatible ExchangeOnlineManagement module, version 3.7.0 or later. Check [module prerequisites](https://learn.microsoft.com/en-us/powershell/exchange/exchange-online-powershell-v2). A supported PowerShell 7 host is preferred. Use a fresh session in the intended tenant and an account with Exchange RBAC access to Get-MessageTraceV2 and, only for detail requests, Get-MessageTraceDetailV2. Verify command availability and scope with the Exchange administrator. No Graph permission is used.

Keep Report.html beside the script. Supply a pre-existing, restricted directory and at least one exact sender, recipient, Internet Message-ID or trace GUID. No wildcard searches. The script uses the current session. It cannot confirm which tenant you intended.

~~~powershell
Import-Module ExchangeOnlineManagement -MinimumVersion 3.7.0 -ErrorAction Stop
Connect-ExchangeOnline -ErrorAction Stop
Get-ConnectionInformation | Select-Object UserPrincipalName, Organization, State
Get-Command Get-MessageTraceV2, Get-MessageTraceDetailV2
~~~

After checking the connection, run from the script folder.

~~~powershell
$end = [datetimeoffset]::UtcNow
$params = @{
    StartDate = $end.AddHours(-2)
    EndDate = $end
    RecipientAddress = 'alex@example.invalid'
    OutputDirectory = 'C:\Audit'
}
try {
    $result = .\Export-EXOMessageTrace.ps1 @params -IncludeDetails -DetailLimit 25
    $result
} finally {
    Disconnect-ExchangeOnline -Confirm:$false
}
~~~

Use -MessageId for the complete Internet Message-ID including any angle brackets. Use -MessageTraceId for the Exchange trace GUID, required for messages sent to more than 1000 recipients. Optional -Status further narrows results. Specify dates with an explicit UTC offset or UTC DateTime values. Localized strings without offsets can be ambiguous.

## Output

Each run creates a unique folder. CSV files are semicolon-separated UTF-8 with BOM. Potential spreadsheet formulas are prefixed with an apostrophe in CSVs.

| File | Contents |
| --- | --- |
| 01-MessageTrace.csv | Received UTC, sender, recipient, delivery status, optional subject, Internet Message-ID, trace GUID and size |
| 02-TraceEvents.csv | UTC event time, trace GUID, recipient, event, action and optional detail text |
| 03-CollectionErrors.csv | Incomplete windows, invalid rows, failed detail queries and omitted details due to the configured cap |
| EXO-MessageTrace.html | Offline French report with totals, status distribution, search, filters, sorting and pagination |

Subjects and free-text event details are omitted by default. -IncludeSubject includes both. Addresses, identifiers, times and actions remain visible even with masking. These are sensitive reports. Do not commit them or attach them wholesale to tickets. Apply your retention policy and restrict access.

## Limits and failure handling

- Last 90 days only. Searches proceed backwards in windows of at most nine days with a one-second overlap. On 5000 rows, resume with EndDate and StartingRecipientAddress from the last row. A repeated cursor or detected boundary tie marks the report partial. Narrow the interval and filters before retrying.
- The first row per trace GUID, recipient and received timestamp is retained. This is a snapshot, not an immutable event history. Very large searches increase memory use for duplicate detection. Service-side delays, changing data and unseen cursor ties can affect completeness.
- A local rolling budget of 90 requests per five minutes covers both cmdlets together. It cannot account for other clients or module-internal retries. Up to three attempts for recognized transient errors. Long retry waits over ten minutes stop the request.
- -IncludeDetails requests events for the first 25 distinct retained rows by default. Set -DetailLimit from 1 through 1000. Detail requests use the original search window and may miss later events. A cap, failed request or empty detail response is reported in CSV 03. With no detail switch, CSV 02 contains the header only.
- HTML previews default to the first 1000 rows of each table. -PreviewRows accepts 1 through 10000. Totals and CSV files include all collected rows.
- A partial run writes its reports, emits a result object and throws. Inspect CSV 03 first. A successful empty query does not prove a message was never sent. Validation or local file errors can stop the run before report generation.

## Timing and display

The HTML header and date columns show UTC to the second in French day/month/year order. Sorting uses raw timestamps. CSV files retain ISO 8601 UTC timestamps with fractional seconds. DurationMs measures elapsed collection time including retries, rate-limit waits and CSV output, excluding connection setup and final HTML rendering. It is also returned for partial runs.

## Tests

~~~powershell
pwsh -NoProfile -File ./tests/Run-Tests.ps1
powershell.exe -NoProfile -File ./tests/Run-Tests.ps1
~~~

36 offline checks passed on PowerShell 7.4.19 using synthetic responses, including 5001 distinct traces, overlap, stalled continuation, transient failures, timing and subject masking. Chromium was used for offline report checks.

Two live RC1 runs on Windows PowerShell 5.1.26100.10248 and PowerShell 7.7.1 each reported 19 traces, 38 events, 20 requests and no anomalies. The intervals differed by several minutes. Only summary screenshots were compared. No row-level equivalence or duration can be inferred. The stable display changes were tested offline. Validate high-volume continuation, throttling and time boundaries in your own tenant.

## Microsoft references

- [Message trace in Exchange Online](https://learn.microsoft.com/en-us/exchange/monitoring/trace-an-email-message/message-trace-modern-eac)
- [Get-MessageTraceV2](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-messagetracev2?view=exchange-ps)
- [Get-MessageTraceDetailV2](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-messagetracedetailv2?view=exchange-ps)

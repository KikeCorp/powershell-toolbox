# Clear-ExchangeDiagnosticLogs

This Windows PowerShell 5.1 tool targets Exchange Server Subscription Edition Mailbox servers. The name describes the inventory scope. **Only daily W3C IIS access logs are eligible for removal.** Exchange diagnostic folders, database logs, message tracking, protocol logs and queues are never cleanup targets. No retention or database setting is changed.

## Prepare a pilot

1. Use a disposable Exchange SE Mailbox server, a 64-bit local Exchange Management Shell and a trusted copy of both PS1 files in the same administrator-controlled directory. The script uses Microsoft.Web.Administration from IIS. No additional PowerShell Gallery dependency is required.
2. Use an account with Exchange read access to all local database copies and paths (Get-MailboxDatabaseCopyStatus and Get-MailboxDatabase), local IIS configuration read access and folder listing and log read rights. Verify RBAC visibility independently. A silently incomplete result cannot be detected in general. Do not assign Organization Management just to run cleanup.
3. For cleanup only, grant delete rights on approved site log files and create a restricted local report directory outside monitored folders. Protect scripts, report paths, IIS configuration and log directories against untrusted writes or renames. Use trusted fixed local volumes without drive aliases. Do not change paths, clocks or topology during a run. Skip collection during investigations or retention holds.
4. Verify archival, legal and incident response requirements. The script does not check SIEM ingestion, archive or restore files. Deleted files bypass the recycle bin. Restore from your own archive if required.

## Run locally

~~~powershell
.\Clear-ExchangeDiagnosticLogs.ps1
.\Clear-ExchangeDiagnosticLogs.ps1 -ReportDirectory D:\Reports\Exchange
.\Clear-ExchangeDiagnosticLogs.ps1 -Cleanup -Category IIS -RetentionDays 30 -MaxDeleteGiB 50 -WhatIf
~~~

Audit returns objects. With ReportDirectory, each real run gets a unique CSV, HTML summary and timestamped log. WhatIf returns objects and messages without reports. Inspect Eligible and OverLimit rows, configuration and source files before authorizing cleanup.

~~~powershell
.\Clear-ExchangeDiagnosticLogs.ps1 -Cleanup -Category IIS -RetentionDays 30 -MaxDeleteGiB 50 -ReportDirectory D:\Reports\Exchange
~~~

The last command prompts before deletion. Declined or failed requests still consume their reservation. Smaller files may fit after an oversized file. The cap applies to logical bytes across both sites in a single run, not to concurrent jobs or a daily total. Do not allow overlapping tasks.

## Scope and safeguards

- RetentionDays accepts 7 to 3650 days, default 30. MaxDeleteGiB accepts 1 to 1024 GiB, default 50. These are tool defaults, not Exchange requirements.
- Only enabled daily W3C file logging on sites named Default Web Site or Exchange Back End with per-site logging is considered. Confirm these are the actual Exchange sites. Other names are ignored. The effective log directory and site ID determine W3SVC folders. Central logging, missing required directories, ambiguous database or queue paths, UNC paths and reparse points block or exclude targets. Mounted volumes beneath a drive letter can therefore be skipped.
- Only direct children named u_exYYMMDD.log with an IIS software line and Fields header in the first 4096 bytes qualify. Filename day (20YY), creation and last modification must clear the UTC cutoff. Keep an extra margin for local rollover. Custom formats, recent copies and rotated suffixes remain untouched.
- The script reads queue settings from Bin/EdgeTransport.exe.config and excludes the Windows and Exchange trees, local EDB and transaction log directories and transport queue paths. Check paths independently on DAG members. No arbitrary cleanup directory parameter exists.
- Header, directory chain, length and timestamps are checked again before deletion. Sharing conflicts are skipped during discovery. A failed deletion or final recheck stops subsequent requests. These checks are not a security boundary against a concurrent privileged process replacing files.
- Diagnostic inventory measures accessible subtrees of Logging, the standard TransportRoles/Logs and HTTPERR paths. Moved transport and HTTPERR logs require manual checks. Reparse points are excluded. Inventory uses logical bytes, ignores files directly under Logging and may be incomplete. Never add detail rows to folder totals.
- FreeBefore and FreeAfter include other processes. DeletedBytes is the sum of confirmed removals. Inspect Blocked, Unsupported, Unavailable, BusyOrUnavailable, Changed, Error, Unconfirmed and OverLimit even when the process succeeds. Blocked audit results are incomplete. A failed report write after deletion cannot undo changes. The journal records BEGIN before a request.

## Scheduling and validation

Use a protected local Windows PowerShell wrapper that initializes the appropriate Exchange session and checks its target before invoking the script. Test the task identity interactively first. Start with audit only. Use -Confirm:$false only after reviewing a pilot, for an approved scheduled cleanup with a separate report retention policy. Map terminating errors to a nonzero process exit code and alert on partial results separately. Disable parallel runs and automatic retries of failed cleanups.

Run the standalone checks from this folder in a fresh process. They use synthetic temporary files, never require Exchange and delete only test data.

~~~powershell
pwsh -NoProfile -File ./tests/Run-Tests.ps1
~~~

Before production, repeat with powershell.exe 5.1 on Windows. Test a junction, a non-default IIS log location, a protected overlap, a locked log, missing RBAC rights and queue keys, WhatIf, reports and a small authorized cleanup on a lab server. Compare local passive copies, UTC cutoff and capped bytes manually. Exchange 2019 CU15 is not a certified target.

## Microsoft references

- [IIS site log configuration](https://learn.microsoft.com/en-us/iis/configuration/system.applicationhost/sites/site/logfile/)
- [Queue paths](https://learn.microsoft.com/en-us/exchange/mail-flow/queues/relocate-queue-database)
- [Message tracking](https://learn.microsoft.com/en-us/exchange/mail-flow/transport-logs/message-tracking)
- [Protocol logging](https://learn.microsoft.com/en-us/exchange/mail-flow/connectors/protocol-logging)

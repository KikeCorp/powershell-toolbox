#Requires -Version 5.1

<#
.SYNOPSIS
    Exports Exchange Online mailbox access statistics to CSV and HTML.
.DESCRIPTION
    Uses an existing Exchange Online session to retrieve LastLogonTime, item
    count and size for user, shared, room and equipment mailboxes. Excludes
    archives. Compares known timestamps with a threshold in full days.
    LastLogonTime does not identify who accessed the mailbox. Missing dates
    and collection errors are reported separately.
.PARAMETER ResultSize
    Maximum number of mailboxes to retrieve. Defaults to 5. Cannot be used
    with All.
.PARAMETER All
    Retrieve all supported mailboxes visible to the connected account.
    Each mailbox requires a separate statistics request.
.PARAMETER ThresholdDays
    Minimum number of elapsed 24-hour periods for AtOrOverThreshold.
    Defaults to 90. Accepts values from 1 to 36500.
.PARAMETER OutputPath
    Parent directory for timestamped report folders. Defaults to .\Reports.
    Choose a private location for mailbox addresses and error details.
.EXAMPLE
    .\Export-EXOMailboxActivity.ps1 -ResultSize 5

    Export statistics for up to five mailboxes using the default threshold.
.EXAMPLE
    .\Export-EXOMailboxActivity.ps1 -All -ThresholdDays 180 -OutputPath C:\Audit

    Export all visible primary mailboxes in scope with a 180-day threshold.
.OUTPUTS
    System.Management.Automation.PSCustomObject
    ReportDirectory, Mailboxes and Summary. Check the Error status for
    individual collection failures in Mailboxes.csv and Report.html.
.NOTES
    Version: 1.0.0
    Author: KikeCorp
    Website: https://kikecorp.eu/
    Requires ExchangeOnlineManagement and Exchange RBAC access to
    Get-EXOMailbox and Get-EXOMailboxStatistics.
    Verify the tenant first. No tenant writes or connection changes.
.LINK
    https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-exomailboxstatistics?view=exchange-ps
#>
[CmdletBinding(DefaultParameterSetName='Sample')]
param(
    [Parameter(ParameterSetName='Sample')]
    [ValidateRange(1,2147483647)][int]$ResultSize = 5,
    [Parameter(Mandatory,ParameterSetName='Tenant')][switch]$All,
    [ValidateRange(1,36500)][int]$ThresholdDays = 90,
    [ValidateNotNullOrEmpty()][string]$OutputPath = '.\Reports'
)
$ErrorActionPreference = 'Stop'
$version = '1.0.0'
$limit = if ($All) { 'Unlimited' } else { $ResultSize }
$types = 'UserMailbox','SharedMailbox','RoomMailbox','EquipmentMailbox'
$boxes = @(Get-EXOMailbox -RecipientTypeDetails $types -ResultSize $limit -ErrorAction Stop)
if (!$boxes.Count) { throw 'No mailboxes in scope. Check the connection and RBAC scope.' }
$start = [datetime]::UtcNow
$folder = Join-Path $OutputPath ('EXO-' + $start.ToString('yyyyMMdd-HHmmss-fff'))
$dir = New-Item -ItemType Directory -Path $folder
$i = 0
$rows = @(foreach ($box in $boxes) {
    $i++
    Write-Progress -Activity 'Mailbox statistics' -Status "$i / $($boxes.Count)" -PercentComplete (100*$i/$boxes.Count)
    $smtp = [string]$box.PrimarySmtpAddress
    $stamp = $days = $size = $items = $detail = $null
    try {
        if ([string]::IsNullOrWhiteSpace($smtp)) { throw 'Missing primary SMTP address.' }
        $stats = @(Get-EXOMailboxStatistics -Identity $smtp -Properties LastLogonTime,TotalItemSize,ItemCount -ErrorAction Stop)
        if ($stats.Count -ne 1 -or $null -eq $stats[0]) { throw "Expected one statistics record, received $($stats.Count)." }
        $s = $stats[0]
        $size = [string]$s.TotalItemSize
        $items = $s.ItemCount
        if (!$s.PSObject.Properties['LastLogonTime']) { throw 'LastLogonTime property missing.' }
        $raw = $s.LastLogonTime
        $status = 'NoDate'
        if (![string]::IsNullOrWhiteSpace([string]$raw)) {
            if ($raw -is [datetimeoffset]) { $dt = $raw.UtcDateTime }
            elseif ($raw -is [datetime]) { $dt = $raw }
            else { $dt = [datetime]::Parse([string]$raw,[cultureinfo]::InvariantCulture,[Globalization.DateTimeStyles]::RoundtripKind) }
            $stamp = $dt.ToString('o')
            if ($dt.Kind -eq [DateTimeKind]::Unspecified) {
                $status = 'UnknownTimeZone'
            } else {
                $elapsed = [datetime]::UtcNow - $dt.ToUniversalTime()
                if ($elapsed.Ticks -lt 0) { $status = 'FutureDate' }
                else {
                    $days = [int][math]::Floor($elapsed.TotalDays)
                    $status = if ($days -ge $ThresholdDays) { 'AtOrOverThreshold' } else { 'Recent' }
                }
            }
        }
    } catch {
        $status = 'Error'
        $detail = $_.Exception.Message
    }
    [pscustomobject]@{
        PrimarySmtpAddress = $smtp
        Type = [string]$box.RecipientTypeDetails
        LastLogonTime = $stamp
        DaysSinceAccess = $days
        Status = $status
        ItemCount = $items
        TotalItemSize = $size
        ErrorMessage = $detail
    }
})
Write-Progress -Activity 'Mailbox statistics' -Completed
$encoding = if ($PSVersionTable.PSVersion.Major -ge 6) { 'utf8BOM' } else { 'UTF8' }
# Prevent spreadsheet formula interpretation in text fields.
$rows | ForEach-Object {
    $copy = $_.PSObject.Copy()
    foreach ($p in $copy.PSObject.Properties) {
        if ($p.Value -is [string] -and $p.Value -match '^\s*[=+@-]') { $p.Value = "'" + $p.Value }
    }
    $copy
} | Export-Csv -LiteralPath (Join-Path $dir.FullName 'Mailboxes.csv') -Delimiter ';' -Encoding $encoding -NoTypeInformation
$counts = ($rows | Group-Object Status | ForEach-Object { "$($_.Name) = $($_.Count)" }) -join ' | '
$head = @'
<meta charset="UTF-8">
<style>
body{font:15px system-ui;color:#19354b;margin:3vw;background:#f6fafb}
table{border-collapse:collapse;background:white;width:100%;font-size:14px}
th,td{text-align:left;padding:.7em;border-bottom:1px solid #dae5eb;overflow-wrap:anywhere}
th{background:#15435a;color:white}tr:nth-child(even){background:#edf5f6}
strong{color:#00695c}h1{font-size:26px}
</style>
'@
$intro = @"
<h1>Exchange Online | Mailbox access</h1>
<p>v$version &middot; $($start.ToString('u')) &middot; Limit $limit &middot; Threshold $ThresholdDays days</p>
<p><strong>$($rows.Count) mailboxes</strong> &nbsp; $counts</p>
<p>Primary mailboxes only. LastLogonTime does not identify the person accessing the mailbox. Missing dates and unknown time zones are not classified as inactivity.</p>
"@
$rows | ConvertTo-Html -Title 'Mailbox access' -Head $head -PreContent $intro |
    Set-Content -LiteralPath (Join-Path $dir.FullName 'Report.html') -Encoding UTF8
[pscustomobject]@{ ReportDirectory=$dir.FullName; Mailboxes=$rows.Count; Summary=$counts }

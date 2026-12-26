#requires -Version 5.1
<#
.SYNOPSIS
Audit Exchange log storage and optionally remove old daily IIS W3C files.
.DESCRIPTION
Run locally in 64-bit Windows PowerShell Exchange Management Shell on a
Mailbox server. Requires IIS administration read access, Exchange read RBAC
for all local databases and copies, and log read access. Cleanup additionally
requires delete rights and a dedicated report directory. See README.md.
No Exchange database, queue, diagnostic or transport log is a cleanup target.
.PARAMETER Cleanup
Request cleanup. Audit is the default.
.PARAMETER Category
Explicitly select IIS when requesting cleanup.
.PARAMETER RetentionDays
Minimum retention in days. Default 30, minimum 7. Uses UTC.
.PARAMETER MaxDeleteGiB
Per-run cap on logical file sizes across all sites. Default 50 GiB.
.PARAMETER ReportDirectory
Existing restricted local folder outside monitored trees for CSV, HTML and log.
.EXAMPLE
.\Clear-ExchangeDiagnosticLogs.ps1 -ReportDirectory D:\Reports\Exchange
.EXAMPLE
.\Clear-ExchangeDiagnosticLogs.ps1 -Cleanup -Category IIS -WhatIf
#>
[CmdletBinding(SupportsShouldProcess,ConfirmImpact='High')]
param(
    [switch]$Cleanup,
    [ValidateSet('IIS')][string]$Category,
    [ValidateRange(7,3650)][int]$RetentionDays=30,
    [ValidateRange(1,1024)][int]$MaxDeleteGiB=50,
    [string]$ReportDirectory
)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'LogSafety.ps1')
if ($Cleanup -and (!$Category -or (!$WhatIfPreference -and !$ReportDirectory))) {
    throw 'Select -Category IIS and supply -ReportDirectory for actual cleanup.'
}
if ($env:OS -ne 'Windows_NT' -or ![Environment]::Is64BitProcess) { throw 'Use 64-bit Windows EMS.' }
$server = $env:COMPUTERNAME
$root = Resolve-LocalDirectory $env:ExchangeInstallPath
$cutoff = [datetime]::UtcNow.AddDays(-$RetentionDays)
$limit = [long]$MaxDeleteGiB * 1GB
$drives = @([IO.DriveInfo]::GetDrives() | Where-Object { $_.DriveType -eq 'Fixed' -and $_.IsReady })
$localRoots = @($drives | ForEach-Object { $_.Name })
$mode = if (!$Cleanup) { 'Audit' } elseif ($WhatIfPreference) { 'Simulation' } else { 'Cleanup' }
$rows = [Collections.Generic.List[object]]::new()
$jobs = [Collections.Generic.List[object]]::new()
$blocked = [Collections.Generic.List[string]]::new()
$journal = $null
function Add-Result {
    param($Family,$Path,$Status,$Bytes=$null,$Files=$null,$Detail='')
    $rows.Add([pscustomobject]@{
        Server=$server; Mode=$mode; Family=$Family; Path=$Path; Status=$Status
        Bytes=$Bytes; Files=$Files; Detail=$Detail
    })
}
function Add-ProtectedPath {
    param([string]$Directory)
    $p = Resolve-LocalDirectory $Directory
    if (!$blocked.Contains($p)) { $blocked.Add($p) }
}
function Write-RunEvent {
    param([string]$Event)
    if ($journal) { [IO.File]::AppendAllText($journal,([datetime]::UtcNow.ToString('o') + " $Event" + [Environment]::NewLine)) }
}
foreach ($drive in $drives) { Add-Result Volume $drive.Name FreeBefore $drive.AvailableFreeSpace }
Add-ProtectedPath $root
Add-ProtectedPath $env:SystemRoot
$protectedOK = $false
try {
    $copies = @(Get-MailboxDatabaseCopyStatus -Server $server -ErrorAction Stop)
    if (!$copies.Count) { throw 'No local database copies returned.' }
    foreach ($copy in $copies) {
        $parts = ([string]$copy.Name).Split('\')
        if ($parts.Count -ne 2 -or !$parts[0] -or $parts[1] -ne $server) { throw 'Ambiguous database copy.' }
        $db = @(Get-MailboxDatabase -Identity $parts[0] -ErrorAction Stop)
        if ($db.Count -ne 1 -or !$db[0].EdbFilePath -or !$db[0].LogFolderPath) { throw 'Missing database paths.' }
        Add-ProtectedPath ([IO.Path]::GetDirectoryName([string]$db[0].EdbFilePath))
        Add-ProtectedPath ([string]$db[0].LogFolderPath)
    }
    $config = [xml]::new()
    $config.XmlResolver = $null
    $config.Load((Join-Path $root 'Bin\EdgeTransport.exe.config'))
    foreach ($key in 'QueueDatabasePath','QueueDatabaseLoggingPath') {
        $nodes = $config.SelectNodes("/configuration/appSettings/add[@key='$key']")
        if ($nodes.Count -ne 1) { throw "Cannot resolve $key" }
        Add-ProtectedPath ($nodes[0].GetAttribute('value'))
    }
    $protectedOK = $true
} catch {
    Add-Result Safety $server Blocked -Detail $_.Exception.Message
    if ($Cleanup) { throw }
}
foreach ($p in $blocked) { Add-Result Exclusion $p Protected }
$inventory = [ordered]@{
    Transport=(Join-Path $root 'TransportRoles\Logs')
    HTTPERR=(Join-Path $env:SystemRoot 'System32\LogFiles\HTTPERR')
}
$logging = Join-Path $root 'Logging'
try {
    Assert-PlainDirectory $logging
    foreach ($sub in ([IO.DirectoryInfo]::new($logging)).EnumerateDirectories()) {
        $inventory["Diagnostics/$($sub.Name)"] = $sub.FullName
    }
} catch { Add-Result Diagnostics $logging Unavailable -Detail $_.Exception.Message }
foreach ($family in $inventory.Keys) {
    $p = $inventory[$family]
    try {
        $usage = Get-TreeUsage $p $blocked.ToArray()
        $state = if ($family -eq 'Transport') { 'NativeRetention' } else { 'AuditOnly' }
        Add-Result $family $p $state $usage.Bytes $usage.Files "Skipped entries: $($usage.Skipped)"
    } catch { Add-Result $family $p Unavailable -Detail $_.Exception.Message }
}

Add-Type -Path (Join-Path $env:SystemRoot 'System32\inetsrv\Microsoft.Web.Administration.dll')
$manager = [Microsoft.Web.Administration.ServerManager]::new()
$sitePaths = @()
try {
    $logSection = $manager.GetApplicationHostConfiguration().GetSection('system.applicationHost/log')
    if ([string]$logSection.GetAttributeValue('centralLogFileMode') -notin 'Site','0') { throw 'Per-site IIS logging required.' }
    foreach ($site in $manager.Sites) {
        if ($site.Name -notin 'Default Web Site','Exchange Back End') { continue }
        $log = $site.LogFile
        if (!$log.Enabled -or $log.LogFormat -ne 'W3C' -or $log.Period -ne 'Daily' -or
            [string]$log.LogTargetW3C -notmatch 'File' -or $site.Id -lt 1) {
            Add-Result IIS $site.Name Unsupported
            continue
        }
        $parent = Resolve-LocalDirectory $log.Directory
        $path = Join-Path $parent ('W3SVC' + $site.Id)
        if ([IO.Path]::GetPathRoot($path) -notin $localRoots) { throw 'Fixed local IIS volume required.' }
        Assert-PlainDirectory $path
        foreach ($excluded in $blocked) {
            if (Test-Overlap $path $excluded) { throw "IIS overlaps protected path: $excluded" }
        }
        $sitePaths += $path
        $total = 0L
        $count = 0
        $eligible = 0L
        $skipped = 0
        foreach ($file in ([IO.DirectoryInfo]::new($path)).EnumerateFiles()) {
            $count++
            $state = Get-LogState $file $cutoff
            if ($state -ne 'Protected') { $total += $file.Length }
            if ($state -eq 'Candidate' -and $protectedOK) {
                $size = $file.Length
                $mtime = $file.LastWriteTimeUtc
                $state = Invoke-LogCheck $file $path $cutoff $size $mtime
                if ($state -eq 'Eligible') {
                    $eligible += $size
                    $jobs.Add([pscustomobject]@{File=$file; Folder=$path; Length=$size; Modified=$mtime})
                }
            }
            if ($state -notin 'Eligible','Recent') { $skipped++ }
            if ($state -in 'BusyOrUnavailable','Changed') { Add-Result IIS $file.FullName $state }
        }
        Add-Result IIS $path Inventory $total $count "Eligible bytes: $eligible / Other or skipped: $skipped"
    }
} finally { $manager.Dispose() }
if (!$sitePaths.Count) {
    if ($Cleanup) { throw 'No supported Exchange IIS site.' }
    Add-Result IIS $server Unsupported
}
if ($ReportDirectory -and !$WhatIfPreference) {
    $reports = Resolve-LocalDirectory $ReportDirectory
    Assert-PlainDirectory $reports
    if ([IO.Path]::GetPathRoot($reports) -notin $localRoots) { throw 'Use a local fixed report drive.' }
    foreach ($p in ($blocked.ToArray() + $sitePaths)) {
        if (Test-Overlap $reports $p) { throw 'Use a separate report directory.' }
    }
    $base = Join-Path $reports ('Exchange-' + [datetime]::UtcNow.ToString('yyyyMMdd-HHmmss') + '-' + [guid]::NewGuid().ToString('N'))
    $journal = "$base.log"
    [IO.File]::Open($journal,'CreateNew','Write','None').Dispose()
    Write-RunEvent "$server $mode UTC cutoff=$($cutoff.ToString('o')) limit=$limit"
}
$used = 0L
$deleted = 0L
$failed = $false
foreach ($job in ($jobs | Sort-Object Modified,Folder)) {
    $file = $job.File
    $state = 'Eligible'
    if ((Get-BudgetDecision $used $job.Length $limit) -eq 'OverLimit') { $state = 'OverLimit' }
    else {
        $used += $job.Length
        if ($Cleanup) {
            if ($PSCmdlet.ShouldProcess($file.FullName,'Delete old IIS W3C log')) {
                Write-RunEvent "BEGIN $($file.FullName) $($job.Length)"
                try {
                    $state = Invoke-LogCheck $file $job.Folder $cutoff $job.Length $job.Modified -Delete
                    if ($state -eq 'DeleteRequested') {
                        if (Test-Path -LiteralPath $file.FullName) { $state = 'Unconfirmed' }
                        else { $state = 'Deleted'; $deleted += $job.Length }
                    }
                } catch { $state = 'Error'; Write-RunEvent $_.Exception.Message }
                Write-RunEvent "$state $($file.FullName)"
                if ($state -ne 'Deleted') { $failed = $true }
            } elseif ($WhatIfPreference) { $state = 'Simulated' }
            else { $state = 'Declined' }
        }
    }
    Add-Result IIS $file.FullName $state $job.Length 1 $job.Modified.ToString('o')
    if ($failed) { break }
}
Add-Result Summary $server DeletedBytes $deleted
foreach ($drive in $drives) { Add-Result Volume $drive.Name FreeAfter $drive.AvailableFreeSpace }
if ($journal) {
    $rows | Select-Object Server,Mode,Family,Path,Status,Bytes,Files,@{Name='Detail';Expression={
        if ($_.Detail -match '^\s*[=+@-]') { "'" + $_.Detail } else { $_.Detail }
    }} | Export-Csv -LiteralPath "$base.csv" -NoTypeInformation -Encoding UTF8 -NoClobber
    $style = '<style>body{font:15px Segoe UI,sans-serif;color:#142e44}th,td{padding:7px;text-align:left}th{background:#153552;color:white}tr:nth-child(even){background:#e5f4f4}</style>'
    $rows | ConvertTo-Html -Title 'Exchange log maintenance' -Head $style -PreContent "<h1>Exchange log maintenance</h1><p>$mode / $RetentionDays days / $MaxDeleteGiB GiB cap. Logical bytes. Do not sum inventory and detail rows.</p>" |
        Out-File -LiteralPath "$base.html" -Encoding UTF8 -NoClobber
    Write-RunEvent "Complete. Deleted bytes=$deleted / reserved bytes=$used / failed=$failed"
}
$rows
if ($failed) { throw 'Cleanup stopped at first failed recheck or deletion. Inspect the journal.' }

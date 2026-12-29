#Requires -Version 5.1

<#
.SYNOPSIS
    Exports Exchange Online message traces and optional recipient events.
.DESCRIPTION
    Reads an existing Exchange Online session. Writes three CSV files and an
    offline French HTML report. Filter by at least one identifier or address.
    Uses overlapping UTC windows, V2 continuation and bounded retries.
.PARAMETER StartDate
    Beginning of the search. Use a UTC DateTime or include an offset.
.PARAMETER EndDate
    End of the search. Defaults to the current UTC time.
.PARAMETER OutputDirectory
    Existing access-controlled directory. Each run creates a new subdirectory.
.PARAMETER SenderAddress
    One envelope sender address.
.PARAMETER RecipientAddress
    One recipient address.
.PARAMETER MessageId
    Full Internet Message-ID header value, including angle brackets if present.
.PARAMETER MessageTraceId
    Exchange Online trace GUID. Use for messages sent to over 1000 recipients.
.PARAMETER Status
    Optional delivery status accepted by Get-MessageTraceV2.
.PARAMETER IncludeDetails
    Request recipient events up to DetailLimit. Gaps are reported in CSV 03.
.PARAMETER DetailLimit
    Maximum recipient traces to investigate. Default 25, maximum 1000.
.PARAMETER IncludeSubject
    Include potentially sensitive subjects and free-text event details.
.PARAMETER PreviewRows
    Maximum rows displayed in each HTML view. CSV output is not truncated.
.EXAMPLE
    .\Export-EXOMessageTrace.ps1 -StartDate ([datetime]::UtcNow.AddHours(-2)) -RecipientAddress 'alex@example.invalid' -OutputDirectory C:\Audit

    Export the last two hours for a recipient, without subjects.
.EXAMPLE
    .\Export-EXOMessageTrace.ps1 -StartDate $start -EndDate $end -MessageId $internetId -IncludeDetails -OutputDirectory C:\Audit

    Export matching recipient traces and their events for a specified range.
.OUTPUTS
    System.Management.Automation.PSCustomObject
    Report path, counts and collection time in milliseconds. Partial runs write the report then throw.
.NOTES
    Version: 1.0.0
    Author: KikeCorp
    Requires ExchangeOnlineManagement 3.7.0 or later and Exchange RBAC access
    to Get-MessageTraceV2 and optionally Get-MessageTraceDetailV2.
    Verify the tenant first. No tenant writes or connection changes.
.LINK
    https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-messagetracev2?view=exchange-ps
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][datetimeoffset]$StartDate,
    [datetimeoffset]$EndDate=[datetimeoffset]::UtcNow,
    [Parameter(Mandatory)][string]$OutputDirectory,
    [string]$SenderAddress,
    [string]$RecipientAddress,
    [string]$MessageId,
    [guid]$MessageTraceId,
    [string]$Status,
    [switch]$IncludeDetails,
    [ValidateRange(1,1000)][int]$DetailLimit=25,
    [switch]$IncludeSubject,
    [ValidateRange(1,10000)][int]$PreviewRows=1000
)
$ErrorActionPreference='Stop'
$start=$StartDate.UtcDateTime
$end=$EndDate.UtcDateTime
$now=[datetime]::UtcNow
if ($start -ge $end -or $end -gt $now -or $start -lt $now.AddDays(-90)) {
    throw 'Use an increasing interval within the last 90 days.'
}
$filters=@{}
foreach ($name in 'SenderAddress','RecipientAddress','MessageId','MessageTraceId','Status') {
    if ($PSBoundParameters.ContainsKey($name)) {
        $value=$PSBoundParameters[$name]
        if ([string]::IsNullOrWhiteSpace($value) -or [string]$value -match '[\r\n*?]' -or
            ($name -eq 'MessageTraceId' -and $value -eq [guid]::Empty)) { throw "Invalid $name" }
        $filters[$name]=$value
    }
}
if (!$SenderAddress -and !$RecipientAddress -and !$MessageId -and !$MessageTraceId) { throw 'Supply an address or message identifier.' }
$null=Get-Command Get-MessageTraceV2 -ErrorAction Stop
if ($IncludeDetails) { $null=Get-Command Get-MessageTraceDetailV2 -ErrorAction Stop }
$root=Get-Item -LiteralPath $OutputDirectory
if ($root -isnot [IO.DirectoryInfo]) { throw 'Expected an existing directory.' }
$template=Get-Content -LiteralPath (Join-Path $PSScriptRoot 'Report.html') -Raw -Encoding UTF8
if (!$template.Contains('<!--DATA-->')) { throw 'Invalid report template.' }
$folder=Join-Path $root.FullName ('EXOTrace-'+$now.ToString('yyyyMMdd-HHmmss')+'-'+[guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($folder)
$schemas=[ordered]@{
    '01-MessageTrace'='ReceivedUtc;SenderAddress;RecipientAddress;Status;Subject;MessageId;MessageTraceId;Size'
    '02-TraceEvents'='EventUtc;MessageTraceId;RecipientAddress;Event;Action;Detail'
    '03-CollectionErrors'='Stage;StartUtc;EndUtc;MessageTraceId;RecipientAddress;Reason'
}
$tables=[ordered]@{}
$writers=@{}
$seen=[Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$jobs=[Collections.Generic.List[object]]::new()
$statuses=@{}
$stats=@{Calls=0;Retries=0;Duplicates=0;Windows=0}
$limits=[Collections.Generic.Queue[datetime]]::new()
function Write-Row {
    param([int]$Number,[AllowEmptyCollection()][object[]]$Values)
    $table=$tables["$Number"]
    if ($Values.Count -ne $table.Columns.Count) { throw "Invalid row width for $Number" }
    $line=[Text.StringBuilder]::new()
    for ($i=0;$i -lt $Values.Count;$i++) {
        $str=[string]$Values[$i]
        if ($Values[$i] -is [string] -and $str -match '^[\s\p{Cf}]*[=+@-]') { $str="'"+$str }
        if ($i) { [void]$line.Append(';') }
        [void]$line.Append('"').Append($str.Replace('"','""')).Append('"')
    }
    $writers[$Number].WriteLine($line.ToString())
    if ($table.Count -lt $PreviewRows) { $table.Rows.Add($Values) }
    $table.Count++
}
function Convert-TraceTime($Value) {
    if ($Value -is [datetimeoffset]) { return $Value.UtcDateTime }
    if ($Value -is [datetime]) {
        if ($Value.Kind -eq 'Unspecified') { return [datetime]::SpecifyKind($Value,'Utc') }
        return $Value.ToUniversalTime()
    }
    if (!$Value) { throw 'Missing timestamp' }
    [datetimeoffset]::Parse([string]$Value,[cultureinfo]::InvariantCulture,[Globalization.DateTimeStyles]::AssumeUniversal).UtcDateTime
}
function Invoke-TraceRead($Query,[switch]$Events) {
    for ($attempt=0;$attempt -lt 3;$attempt++) {
        while ($limits.Count -and $limits.Peek() -le [datetime]::UtcNow.AddMinutes(-5)) { $null=$limits.Dequeue() }
        if ($limits.Count -ge 90) {
            $wait=($limits.Peek().AddSeconds(301)-[datetime]::UtcNow).TotalSeconds
            Start-Sleep -Seconds ([math]::Max(1,[int][math]::Ceiling($wait)))
            $null=$limits.Dequeue()
        }
        $limits.Enqueue([datetime]::UtcNow)
        $stats.Calls++
        try {
            if ($Events) { $batch=@(Get-MessageTraceDetailV2 @Query -ErrorAction Stop) }
            else { $batch=@(Get-MessageTraceV2 @Query -ErrorAction Stop) }
            return $batch
        } catch {
            $http=[string]$_.Exception.Response.StatusCode
            if ($http -match '^[A-Za-z]+$' -and $_.Exception.Response.StatusCode -is [enum]) { $http=[string][int]$_.Exception.Response.StatusCode }
            $hint=$http+' '+$_.Exception.Message
            if ($attempt -eq 2 -or $hint -notmatch '(?i)\b(429|502|503|504)\b|throttl|too many requests|timed? out') { throw }
            $stats.Retries++
            $seconds=5*($attempt+1)
            if ($hint -match '429|throttl|too many requests') { $seconds=301 }
            $retry=$_.Exception.Response.Headers.RetryAfter
            if ($null -ne $retry.Delta) { $seconds=[math]::Ceiling($retry.Delta.TotalSeconds) }
            elseif ($retry.Date) { $seconds=[math]::Ceiling(($retry.Date-[datetimeoffset]::UtcNow).TotalSeconds) }
            if ($seconds -gt 600) { throw }
            Start-Sleep -Seconds ([math]::Max(1.0,$seconds))
        }
    }
}
function Get-SafeReason($Record) {
    $msg=$Record.Exception.Message
    if ($msg -match '\b(400|401|403|404|429|500|502|503|504)\b') { return "Request failed ($($Matches[1]))" }
    if ($msg -in 'Invalid trace row','Missing timestamp','No events returned','Invalid event','Continuation stalled','Ambiguous continuation','Invalid continuation') { return $msg }
    $Record.Exception.GetType().Name
}
function Read-Window([datetime]$From,[datetime]$Until) {
    $stats.Windows++
    $query=$filters.Clone()
    $query.StartDate=$From
    $query.EndDate=$Until
    $query.ResultSize=5000
    $cursors=[Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    try {
        do {
            $rows=@(Invoke-TraceRead $query)
            foreach ($r in $rows) {
                try {
                    $when=Convert-TraceTime $r.Received
                    $id=([guid]$r.MessageTraceId).ToString()
                    $to=[string]$r.RecipientAddress
                    if (!$to -or $id -eq [guid]::Empty.ToString() -or !$r.Status -or $when -lt $From -or $when -gt $Until) { throw 'Invalid trace row' }
                } catch {
                    Write-Row 3 @('TraceRow',$From.ToString('o'),$Until.ToString('o'),'','','Invalid trace row')
                    continue
                }
                $key="$id|$($when.Ticks)|$to"
                if (!$seen.Add($key)) { $stats.Duplicates++; continue }
                $subject=if ($IncludeSubject) { [string]$r.Subject } else { '' }
                $statuses[[string]$r.Status]++
                Write-Row 1 @($when.ToString('o'),[string]$r.SenderAddress,$to,[string]$r.Status,$subject,[string]$r.MessageId,$id,$r.Size)
                if ($IncludeDetails -and $jobs.Count -lt $DetailLimit) {
                    $jobs.Add(@{MessageTraceId=[guid]$id;RecipientAddress=$to;StartDate=$From;EndDate=$Until})
                }
            }
            if ($rows.Count -lt $query.ResultSize) { break }
            $last=$rows[-1]
            $cursor=Convert-TraceTime $last.Received
            $address=[string]$last.RecipientAddress
            if (!$address -or $cursor -gt $query.EndDate -or $cursor -lt $From) { throw 'Invalid continuation' }
            if (!$cursors.Add("$($cursor.Ticks)|$address")) { throw 'Continuation stalled' }
            $previous=$rows[-2]
            if ((Convert-TraceTime $previous.Received) -eq $cursor -and $previous.RecipientAddress -eq $address) { throw 'Ambiguous continuation' }
            if ($cursor -eq $From) { throw 'Ambiguous continuation' }
            $query.EndDate=$cursor
            $query.StartingRecipientAddress=$address
        } while ($true)
    } catch {
        Write-Row 3 @('Trace',$From.ToString('o'),$Until.ToString('o'),'','',(Get-SafeReason $_))
    }
}
try {
    $n=0
    foreach ($key in $schemas.Keys) {
        $n++
        $tables["$n"]=@{Columns=$schemas[$key].Split(';');Rows=[Collections.Generic.List[object]]::new();Count=0}
        $writers[$n]=[IO.StreamWriter]::new((Join-Path $folder "$key.csv"),$false,[Text.UTF8Encoding]::new($true))
        $writers[$n].WriteLine($schemas[$key])
    }
    $timer=[Diagnostics.Stopwatch]::StartNew()
    $upper=$end
    while ($upper -gt $start) {
        $lower=$upper.AddDays(-9)
        if ($lower -lt $start) { $lower=$start }
        Read-Window $lower $upper
        if ($lower -eq $start) { break }
        $upper=$lower.AddSeconds(1)
    }
    if ($IncludeDetails -and $tables['1'].Count -gt $jobs.Count) {
        $skipped=$tables['1'].Count-$jobs.Count
        Write-Row 3 @('DetailLimit',$start.ToString('o'),$end.ToString('o'),'','',"$skipped trace(s) skipped")
    }
    foreach ($job in $jobs) {
        try {
            $events=@(Invoke-TraceRead $job -Events)
            if (!$events.Count) { throw 'No events returned' }
            foreach ($e in $events) {
                if (!$e.Event) { throw 'Invalid event' }
                $stamp=Convert-TraceTime $e.Date
                $detail=if ($IncludeSubject) { [string]$e.Detail } else { '' }
                Write-Row 2 @($stamp.ToString('o'),$job.MessageTraceId.ToString(),$job.RecipientAddress,[string]$e.Event,[string]$e.Action,$detail)
            }
        } catch {
            Write-Row 3 @('Detail',$job.StartDate.ToString('o'),$job.EndDate.ToString('o'),$job.MessageTraceId.ToString(),$job.RecipientAddress,(Get-SafeReason $_))
        }
    }
} finally { foreach ($writer in $writers.Values) { $writer.Dispose() } }
$timer.Stop()
$payload=@{DurationMs=$timer.ElapsedMilliseconds;Start=$start.ToString('o');End=$end.ToString('o');Runtime=$PSVersionTable.PSVersion.ToString()
    Details=[bool]$IncludeDetails;Subjects=[bool]$IncludeSubject;Stats=$stats;Statuses=$statuses;Tables=$tables}
$json=ConvertTo-Json -InputObject $payload -Depth 9 -Compress
$json=$json.Replace('&','\u0026').Replace('<','\u003c').Replace('>','\u003e')
$path=Join-Path $folder 'EXO-MessageTrace.html'
[IO.File]::WriteAllText($path,$template.Replace('<!--DATA-->',$json),[Text.UTF8Encoding]::new($false))
[pscustomobject]@{Report=$path;DurationMs=$timer.ElapsedMilliseconds;Traces=$tables['1'].Count;Events=$tables['2'].Count;CollectionErrors=$tables['3'].Count
    Partial=($tables['3'].Count -gt 0);Requests=$stats.Calls;Retries=$stats.Retries;Duplicates=$stats.Duplicates}
if ($tables['3'].Count) { throw "Incomplete collection. See 03-CollectionErrors.csv in $folder" }

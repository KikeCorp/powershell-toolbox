#Requires -Version 5.1
param([string]$SampleDirectory)
$ErrorActionPreference='Stop'
$tool=Join-Path (Split-Path $PSScriptRoot) 'Export-EXOMessageTrace.ps1'
$test=@{Passed=0;Mode='Basic';Calls=0;Sleeps=0;Details=0}
$ending=[datetime]::UtcNow.AddMinutes(-10)
$trace=[guid]::NewGuid()
$subjectText='=SUM(1,2)</script>'
function Assert-True($Ok,$Name) {
    if (!$Ok) { throw "FAILED $Name" }
    $test.Passed++
    Write-Host "PASS $Name"
}
function Start-Sleep($Seconds) { $test.Sleeps++;$test.Wait=$Seconds }
function New-Trace($Address,$Time) {
    [pscustomobject]@{SenderAddress='support@example.invalid';RecipientAddress=$Address;MessageId='<case@example.invalid>'
        MessageTraceId=$trace;Received=$Time;Status='Delivered';Subject=$subjectText;Size=234}
}
function Get-MessageTraceV2 {
    [CmdletBinding()]
    param($SenderAddress,$RecipientAddress,$MessageId,$MessageTraceId,$Status,$StartDate,$EndDate,$StartingRecipientAddress,$ResultSize)
    $test.Calls++
    $test.Filters=@($SenderAddress,$RecipientAddress,$MessageId,$MessageTraceId,$Status)
    if ($EndDate -le $StartDate -or ($EndDate-$StartDate).TotalDays -gt 10 -or $ResultSize -ne 5000) { throw 'invalid window' }
    switch ($test.Mode) {
        Empty { return }
        Denied { throw '403 PRIVATE-DATA' }
        Invalid { return @{Status='Failed'} }
        Retry { if ($test.Calls -eq 1) { throw 'HTTP 429' } }
        Busy { throw '503 busy' }
        Boundary { return New-Trace 'shared@example.invalid' $ending.AddDays(-9) }
        Large {
            if ($StartingRecipientAddress) {
                $test.Cursor=$StartingRecipientAddress
                $test.Time=$EndDate
                New-Trace $StartingRecipientAddress $EndDate
                New-Trace 'last@example.invalid' $EndDate.AddSeconds(-1)
                return
            }
            foreach ($i in 1..5000) { New-Trace "a$i@example.invalid" $ending.AddSeconds(-$i) }
            return
        }
        Stuck {
            $r=New-Trace 'a@example.invalid' $ending.AddSeconds(-100)
            foreach ($i in 1..4999) { $r }
            New-Trace 'b@example.invalid' $ending.AddSeconds(-100)
            return
        }
        Tie {
            $r=New-Trace 'a@example.invalid' $ending.AddSeconds(-100)
            foreach ($i in 1..5000) { $r }
            return
        }
    }
    New-Trace 'alex@example.invalid' $ending.AddMinutes(-1)
    $other=New-Trace 'lea@example.invalid' $ending.AddMinutes(-1)
    $other.Status='Failed'
    $other
}
function Get-MessageTraceDetailV2 {
    [CmdletBinding()]
    param($MessageTraceId,$RecipientAddress,$StartDate,$EndDate)
    $test.Details++
    if ($MessageTraceId -ne $trace -or !$RecipientAddress -or !$StartDate -or !$EndDate) { throw 'bad detail parameters' }
    if ($test.Mode -eq 'NoEvents') { return }
    if ($test.Mode -eq 'DetailError') { throw '403 PRIVATE-DATA' }
    [pscustomobject]@{Date=$ending;Event='Receive';Action='';Detail='sensitive-text'}
}
function Read-Rows($Index) {
    $file=Get-ChildItem (Split-Path $result.Report) -Filter "0$Index-*.csv"
    Import-Csv -LiteralPath $file.FullName -Delimiter ';'
}
function Get-Sample($Name) {
    if ($SampleDirectory) { Copy-Item $result.Report (Join-Path $SampleDirectory "$Name.html") }
}
$temp=[IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString('N'))))
$opts=@{OutputDirectory=$temp.FullName;SenderAddress='support@example.invalid';StartDate=$ending.AddHours(-2);EndDate=$ending}
try {
    Assert-True ((Get-Help $tool -Full).Synopsis -like '*Exchange Online*') 'help'
    foreach ($case in 'NoFilter','Reversed','Old','Wildcard') {
        $invalid=$opts.Clone()
        switch ($case) {
            NoFilter { $invalid.Remove('SenderAddress') }
            Reversed { $invalid.StartDate=$ending }
            Old { $invalid.StartDate=$ending.AddDays(-91) }
            Wildcard { $invalid.SenderAddress='*' }
        }
        $caught=$false
        try { $null=& $tool @invalid } catch { $caught=$true }
        Assert-True ($caught -and !$test.Calls) "reject $case"
    }
    $result=& $tool @opts -IncludeDetails
    Get-Sample 'Example'
    $rows=@(Read-Rows 1)
    $html=Get-Content $result.Report -Raw -Encoding UTF8
    Assert-True ($result.Traces -eq 2 -and $rows.Count -eq 2) 'two recipients'
    Assert-True ($result.Events -eq 2 -and $test.Details -eq 2) 'details per recipient'
    Assert-True (!$rows[0].Subject -and !(@(Read-Rows 2)[0].Detail)) 'default masking CSV'
    Assert-True (!$html.Contains('sensitive-text') -and !$html.Contains('SUM(1,2)')) 'default masking HTML'
    Assert-True ($rows[0].ReceivedUtc -like '*Z') 'UTC'
    Assert-True ($result.DurationMs -is [long] -and $result.DurationMs -ge 0) 'elapsed milliseconds'
    Assert-True ($html.Contains('"DurationMs":'+$result.DurationMs)) 'HTML and output share elapsed time'
    Assert-True ($rows[0].ReceivedUtc -eq $ending.AddMinutes(-1).ToString('o')) 'CSV retains ISO precision'
    Assert-True (!$result.Partial -and !(Read-Rows 3)) 'no issues'
    $result=& $tool @opts -RecipientAddress 'alex@example.invalid' -Status Delivered -MessageTraceId $trace -MessageId '<case@example.invalid>' -IncludeSubject -PreviewRows 1
    Get-Sample 'Escaped'
    Assert-True (($test.Filters -join '|') -eq "support@example.invalid|alex@example.invalid|<case@example.invalid>|$trace|Delivered") 'filters forwarded'
    Assert-True (@(Read-Rows 1)[0].Subject.StartsWith("'=")) 'formula protection'
    $html=Get-Content $result.Report -Raw -Encoding UTF8
    Assert-True (!$html.Contains('=SUM(1,2)</script>')) 'HTML escaping'
    Assert-True ($html.Contains('SUM(1,2)') -and !$html.Contains('lea@example.invalid') -and @(Read-Rows 1).Count -eq 2) 'preview cap'
    $test.Mode='Retry';$test.Calls=0
    $result=& $tool @opts
    Assert-True ($result.Retries -eq 1 -and $result.Requests -eq 2 -and $test.Wait -ge 300) '429 retry'
    $test.Mode='Empty'
    $result=& $tool @opts
    Get-Sample 'Empty'
    Assert-True (!$result.Partial -and !$result.Traces -and !(Read-Rows 1)) 'empty results'
    $test.Mode='Boundary'
    $result=& $tool -OutputDirectory $temp.FullName -SenderAddress 'support@example.invalid' -StartDate $ending.AddDays(-15) -EndDate $ending
    Assert-True ($result.Traces -eq 1 -and $result.Duplicates -eq 1 -and $result.Requests -eq 2) 'overlap deduplication'
    $test.Mode='Large'
    $result=& $tool @opts
    Assert-True ($result.Traces -eq 5001 -and @(Read-Rows 1).Count -eq 5001) 'over 5000 rows'
    Assert-True ($test.Time -eq $ending.AddSeconds(-5000) -and $test.Cursor -eq 'a5000@example.invalid') 'continuation cursor'
    Assert-True ($result.Duplicates -eq 1) 'boundary recipient'
    foreach ($case in 'Stuck','Tie','Busy','Denied','Invalid','DetailError','NoEvents','Capped') {
        $test.Mode=$case
        $captured=[Collections.Generic.List[object]]::new()
        $caught=$false
        try { & $tool @opts -IncludeDetails -DetailLimit 1 | ForEach-Object { $captured.Add($_) } }
        catch { $caught=$_.Exception.Message -like 'Incomplete collection*' }
        $result=$captured[0]
        Assert-True ($caught -and $result.Partial -and (Read-Rows 3)) "partial $case"
        if ($case -eq 'Busy') { Assert-True ($result.Requests -eq 3) 'bounded retries' }
        if ($case -eq 'Denied') { Assert-True ($result.Requests -eq 1 -and !(Get-Content $result.Report -Raw).Contains('PRIVATE-DATA')) 'no retry or raw error for 403' }
        if ($case -eq 'Capped') {
            Get-Sample 'Partial'
            Assert-True ($result.DurationMs -is [long] -and $result.DurationMs -ge 0) 'partial timing'
            Assert-True ($result.Events -eq 1 -and (Read-Rows 3).Stage -eq 'DetailLimit') 'detail limit visible'
        }
    }
    Write-Host "$($test.Passed) checks passed"
} finally { $temp.Delete($true) }

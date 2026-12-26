#requires -Version 5.1
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
. (Join-Path $root 'LogSafety.ps1')
$main = Join-Path $root 'Clear-ExchangeDiagnosticLogs.ps1'
function Assert-True($Check,$Label) {
    if (!$Check) { throw "FAILED: $Label" }
    Write-Host "PASS $Label"
}
function Assert-Rejection([scriptblock]$Action,$Label) {
    $rejected=$false
    try { & $Action | Out-Null } catch { $rejected=$true }
    Assert-True $rejected $Label
}
Assert-True (Test-Overlap 'D:\Db' 'd:\DB\Logs') 'ancestor'
Assert-True (Test-Overlap 'D:\Db\Logs' 'd:\DB') 'descendant'
Assert-True (!(Test-Overlap 'D:\Db' 'D:\Db2')) 'sibling'
foreach ($bad in 'C:\','\\host\share','C:\a\..\x','C:\a\file:ads','D:\a\link.','C:\folder\*','C:\PROGRA~1') {
    Assert-Rejection { Resolve-LocalDirectory $bad } "reject $bad"
}
Assert-Rejection { & $main -Cleanup -WhatIf } 'explicit category'
Assert-Rejection { & $main -RetentionDays 6 } 'minimum retention'
Assert-Rejection { & $main -Cleanup -Category IIS } 'journal required'
Assert-True ((Get-BudgetDecision 49GB 1GB 50GB) -eq 'WithinLimit') 'exact cap'
Assert-True ((Get-BudgetDecision 49GB (1GB+1) 50GB) -eq 'OverLimit') 'over cap'
$temp = [IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString('N'))))
try {
    $cutoff = [datetime]::UtcNow.AddDays(2)
    $fixture = "#Software: Microsoft Internet Information Services 10.0`r`n#Fields: date time`r`n"
    foreach ($name in 'E0000000012.log','mail.que','u_ex220230.log','u_ex210201.log.bak','u_ex991201.log','u_ex210201.log','u_ex210202.log') {
        $path = Join-Path $temp.FullName $name
        [IO.File]::WriteAllText($path,$fixture)
        if ($name -notin 'u_ex210201.log','u_ex210202.log') {
            Assert-True ((Get-LogState ([IO.FileInfo]::new($path)) $cutoff) -ne 'Candidate') "exclude $name"
        }
    }
    $f = [IO.FileInfo]::new((Join-Path $temp.FullName 'u_ex210201.log'))
    Assert-True ((Get-LogState $f ([datetime]::UtcNow.AddDays(-30))) -eq 'Recent') 'recent timestamps'
    Assert-True ((Get-LogState $f $cutoff) -eq 'Candidate') 'old daily file'
    $params = @{File=$f;Directory=$temp.FullName;Cutoff=$cutoff;Length=$f.Length;Modified=$f.LastWriteTimeUtc}
    Assert-True ((Invoke-LogCheck @params) -eq 'Eligible' -and [IO.File]::Exists($f.FullName)) 'audit leaves fixture'
    $handle = [IO.File]::Open($f.FullName,'Open','ReadWrite','None')
    try {
        $busy = Invoke-LogCheck @params
        Assert-True ($busy -eq 'BusyOrUnavailable') 'locked fixture skipped'
    } finally { $handle.Dispose() }
    [IO.File]::AppendAllText($f.FullName,'changed')
    Assert-True ((Invoke-LogCheck @params -Delete) -eq 'Changed') 'changed between scans'
    [IO.File]::WriteAllText($f.FullName,'not IIS')
    $f.Refresh()
    $params.Length = $f.Length
    $params.Modified = $f.LastWriteTimeUtc
    Assert-True ((Invoke-LogCheck @params -Delete) -eq 'OtherFormat') 'header mismatch'
    $f = [IO.FileInfo]::new((Join-Path $temp.FullName 'u_ex210202.log'))
    $status = Invoke-LogCheck $f $temp.FullName $cutoff $f.Length $f.LastWriteTimeUtc -Delete
    Assert-True ($status -eq 'DeleteRequested' -and ![IO.File]::Exists($f.FullName)) 'only selected fixture removed'
    if ($env:OS -ne 'Windows_NT') {
        $link = Join-Path $temp.FullName 'redirect'
        New-Item -ItemType SymbolicLink -Path $link -Target $temp.FullName | Out-Null
        try { Assert-Rejection { Assert-PlainDirectory $link } 'reparse directory' }
        finally { [IO.Directory]::Delete($link) }
    }
    $usage = Get-TreeUsage $temp.FullName @()
    Assert-True ($usage.Files -eq 6) 'other fixtures intact'
} finally { [IO.Directory]::Delete($temp.FullName,$true) }

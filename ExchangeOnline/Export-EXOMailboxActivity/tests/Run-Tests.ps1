#Requires -Version 5.1
$ErrorActionPreference = 'Stop'
$scriptPath = Join-Path (Split-Path $PSScriptRoot -Parent) 'Export-EXOMailboxActivity.ps1'
$help = Get-Help $scriptPath -Full
if ($help.Synopsis -notlike 'Exports Exchange Online*' -or $help.examples.example.Count -ne 2) {
    throw 'Missing synopsis or examples.'
}
foreach ($name in 'ResultSize','All','ThresholdDays','OutputPath') {
    if (!($help.parameters.parameter | Where-Object { $_.name -eq $name -and $_.description })) {
        throw "Missing help for $name."
    }
}
function Get-EXOMailbox($RecipientTypeDetails,$ResultSize,$ErrorAction){
    $n = if ($ResultSize -eq 'Unlimited'){8}else{$ResultSize}
    1..$n | ForEach-Object { [pscustomobject]@{PrimarySmtpAddress="box$_@example.org";RecipientTypeDetails='UserMailbox'} }
}
function Get-EXOMailboxStatistics($Identity,$Properties,$ErrorAction){
    $date = switch ($Identity.Split('@')[0]){
        box1 {[datetime]::UtcNow}
        box2 {[datetime]::UtcNow.AddDays(-90)}
        box3 {$null}
        box4 {throw '=test<script>'}
        box5 {[datetime]::SpecifyKind([datetime]::Now,'Unspecified')}
        box6 {[datetime]::UtcNow.AddDays(1)}
        box7 {return}
        box8 {[datetime]::UtcNow.AddDays(-1)}
    }
    [pscustomobject]@{LastLogonTime=$date;ItemCount=12;TotalItemSize='200 KB'}
}
$root = Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString())
try {
    foreach ($params in @(@{}, @{All=$true}, @{ResultSize=2; ThresholdDays=91})) {
        $report = & $scriptPath @params -OutputPath $root
        $expected = 'Recent','AtOrOverThreshold','NoDate','Error','UnknownTimeZone','FutureDate','Error','Recent'
        $count = if ($params.All) { 8 } elseif ($params.ResultSize) { 2 } else { 5 }
        if ($params.ThresholdDays) { $expected[1] = 'Recent' }
        $rows = Import-Csv -LiteralPath (Join-Path $report.ReportDirectory 'Mailboxes.csv') -Delimiter ';'
        if ($report.Mailboxes -ne $count -or $rows.Count -ne $count) { throw 'Incorrect count.' }
        if (($rows.Status -join ',') -ne ($expected[0..($count-1)] -join ',')) { throw 'Unexpected status.' }
        if ($rows[1].DaysSinceAccess -ne '90') { throw 'Incorrect elapsed days.' }
        $html = Get-Content -LiteralPath (Join-Path $report.ReportDirectory 'Report.html') -Raw
        if ($html -notmatch 'box1@example.org' -or $html -match '<script>') { throw 'HTML export failed.' }
        if ($count -gt 3 -and $rows[3].ErrorMessage -notlike "'=*") { throw 'Unsafe CSV value.' }
    }
    'Offline tests passed.'
} finally {
    if (Test-Path -LiteralPath $root) { Remove-Item -LiteralPath $root -Recurse -Force }
}

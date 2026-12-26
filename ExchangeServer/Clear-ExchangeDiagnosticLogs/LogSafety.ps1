# Internal helpers. Only ordinary local paths are accepted for IIS cleanup.
function Resolve-LocalDirectory {
    param([string]$Path)
    $expanded = [Environment]::ExpandEnvironmentVariables($Path)
    if ($expanded -notmatch '^[A-Za-z]:\\[^\\]' -or $expanded.Substring(2) -match '[:%*?"/<>|~]' -or
        $expanded -match '(^|\\)\.{1,2}(\\|$)|[. ](\\|$)|\\\\') {
        throw "Unsafe or unresolved directory: $Path"
    }
    [IO.Path]::GetFullPath($expanded).TrimEnd('\')
}

function Assert-PlainDirectory {
    param([string]$Path)
    $dir = [IO.DirectoryInfo]::new($Path)
    while ($null -ne $dir) {
        $dir.Refresh()
        if (!$dir.Exists -or ($dir.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
            throw "Inaccessible directory or reparse point: $($dir.FullName)"
        }
        $dir = $dir.Parent
    }
}

function Test-Overlap {
    param([string]$Left,[string]$Right)
    $a = $Left.TrimEnd('\') + '\'
    $b = $Right.TrimEnd('\') + '\'
    $a.StartsWith($b,[StringComparison]::OrdinalIgnoreCase) -or
        $b.StartsWith($a,[StringComparison]::OrdinalIgnoreCase)
}

function Get-LogState {
    param([IO.FileInfo]$File,[datetime]$Cutoff)
    $File.Refresh()
    if (!$File.Exists -or ($File.Attributes -band ([IO.FileAttributes]::ReparsePoint -bor
        [IO.FileAttributes]::ReadOnly -bor [IO.FileAttributes]::System -bor [IO.FileAttributes]::Offline))) {
        return 'Protected'
    }
    if ($File.Name -cnotmatch '^u_ex([0-9]{6})\.log\z') { return 'OtherFormat' }
    $day = [datetime]::MinValue
    if (![datetime]::TryParseExact(('20' + $Matches[1]),'yyyyMMdd',[cultureinfo]::InvariantCulture,
        [Globalization.DateTimeStyles]::None,[ref]$day)) { return 'OtherFormat' }
    if ($File.LastWriteTimeUtc -ge $Cutoff -or $File.CreationTimeUtc -ge $Cutoff -or
        $day.AddDays(1) -gt $Cutoff.Date) { return 'Recent' }
    'Candidate'
}

function Invoke-LogCheck {
    param([IO.FileInfo]$File,[string]$Directory,[datetime]$Cutoff,
          [long]$Length,[datetime]$Modified,[switch]$Delete)
    Assert-PlainDirectory $Directory
    if ($File.DirectoryName -ne $Directory -or (Get-LogState $File $Cutoff) -ne 'Candidate' -or
        $File.Length -ne $Length -or $File.LastWriteTimeUtc -ne $Modified) { return 'Changed' }
    try {
        # Deny readers and writers. Keep the handle open through the delete request.
        $stream = [IO.File]::Open($File.FullName,'Open','Read','Delete')
    } catch [IO.IOException] { return 'BusyOrUnavailable' }
    try {
        $buffer = [byte[]]::new(4096)
        $n = $stream.Read($buffer,0,$buffer.Length)
        $header = [Text.Encoding]::ASCII.GetString($buffer,0,$n)
        if ($header -cnotmatch '^#Software: Microsoft Internet Information Services ' -or
            $header -cnotmatch '(?m)^#Fields: ' ) { return 'OtherFormat' }
        Assert-PlainDirectory $Directory
        if ((Get-LogState $File $Cutoff) -ne 'Candidate' -or $stream.Length -ne $Length -or
            $File.Length -ne $Length -or $File.LastWriteTimeUtc -ne $Modified) { return 'Changed' }
        if ($Delete) {
            [IO.File]::Delete($File.FullName)
            return 'DeleteRequested'
        }
        'Eligible'
    } finally { $stream.Dispose() }
}

function Get-BudgetDecision {
    param([long]$Used,[long]$Size,[long]$Limit)
    if ($Size -lt 0 -or $Used -lt 0 -or $Size -gt ($Limit - $Used)) { return 'OverLimit' }
    'WithinLimit'
}

function Get-TreeUsage {
    param([string]$Path,[string[]]$Excluded)
    Assert-PlainDirectory $Path
    $pending = [Collections.Generic.Stack[string]]::new()
    $pending.Push($Path)
    [long]$bytes = 0
    [long]$count = 0
    $skipped = 0
    while ($pending.Count) {
        $current = $pending.Pop()
        if ($Excluded -contains $current) { $skipped++; continue }
        Assert-PlainDirectory $current
        foreach ($entry in ([IO.DirectoryInfo]::new($current)).EnumerateFileSystemInfos()) {
            if ($entry.Attributes -band [IO.FileAttributes]::ReparsePoint) { $skipped++; continue }
            if ($entry -is [IO.DirectoryInfo]) { $pending.Push($entry.FullName) }
            else { $count++; $bytes += $entry.Length }
        }
    }
    [pscustomobject]@{Bytes=$bytes; Files=$count; Skipped=$skipped}
}

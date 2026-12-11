#requires -Version 5.1
<#
.SYNOPSIS
    Creates verified Git repository and development environment backups
    on local or SMB network storage.

.DESCRIPTION
    Backup-Dev is a configuration-driven PowerShell utility designed to
    protect Git repositories and selected local development state using
    portable Git bundles and independently verifiable backup snapshots.

    The script supports public and private remote repositories using
    existing Git authentication and an optional local Git repository.

    The script provides:

        Git repository backup:
        - Full mirror clones of configured remote repositories.
        - Portable Git bundles containing mirrored refs and objects.
        - Git bundle verification and test restoration of remote bundles.
        - Full Git object integrity checks using git fsck.
        - Optional local repository bundle, including HEAD.

        Local development state:
        - Binary patches for staged and unstaged tracked changes.
        - Recording of the current HEAD commit for restoration.
        - ZIP archive of tracked and nonignored untracked files,
          subject to Git archive behavior.
        - Temporary Git index without replacing the active index.
        - Export of selected local Git configuration settings.

        Visual Studio Code configuration:
        - User settings and keyboard shortcuts, when present.
        - Installed extension inventory, including version numbers.

        Backup management:
        - Daily snapshots retaining the latest published daily copy.
        - Monthly snapshots retaining the first published monthly copy.
        - Configurable daily, monthly and log retention periods.
        - SHA256 manifests and verification of published backup files.
        - Temporary staging directories before snapshot publication.
        - Preservation of old snapshot directories without a manifest.

        Resilience and concurrency:
        - Exclusive file locking on local and SMB storage.
        - Recovery of interrupted daily snapshot replacements across dates.
        - Recovery before remote Git operations, after configuration checks.
        - Rollback to the previous daily snapshot when available.
        - Quarantine of corrupted daily copies during recovery.
        - Detection and preservation of orphaned partial snapshots.
        - Transcript logging and explicit process exit codes.
        - Cleanup of temporary working files on normal script termination.

    The script is designed for unattended execution through Windows Task
    Scheduler using a Windows account with existing access to the remote
    repositories and the backup destination.

.PARAMETER ConfigPath
    Specifies the path to the JSON configuration file.

    The configuration defines the following properties:
        destination      Existing local directory or UNC backup path.
        repositories     Remote repository names and HTTPS or SSH URLs.
        localRepository  Optional local Git repository path.
        includeVSCode    Enables Visual Studio Code configuration export.
        dailyDays        Number of calendar days to retain.
        monthlyMonths    Number of calendar months to retain.
        logDays          Number of calendar days of logs to retain.

    Retention periods include the current calendar day or month.
    Do not embed passwords, access tokens or other credentials in the
    configuration file or repository URLs.

.EXAMPLE
    .\Backup-Dev.ps1 -ConfigPath .\backup.local.json

    Runs a backup using the specified local JSON configuration file.

.EXAMPLE
    .\Backup-Dev.ps1 -ConfigPath 'C:\Dev\Scripts\backup.local.json'

    Runs a backup using an absolute configuration path, suitable for
    execution from a different working directory.

.EXAMPLE
    powershell.exe -NoProfile -NonInteractive -ExecutionPolicy RemoteSigned -File "C:\Dev\Scripts\Backup-Dev.ps1" -ConfigPath "C:\Dev\Scripts\backup.local.json"

    Runs the script in a noninteractive Windows PowerShell process,
    suitable for Windows Task Scheduler.

.INPUTS
    None. The script reads its configuration from a JSON file.

.OUTPUTS
    Git bundles, optional local development files, SHA256 manifests,
    daily and monthly backup directories, and transcript logs.

    Process exit codes:
        0 - Backup completed successfully.
        1 - Backup failed or an exclusive lock could not be acquired.

.NOTES
    Author          : KikeCorp
    Version         : 1.0.0
    Release Date    : 2026-12-11
    Requirements    : Windows PowerShell 5.1, Git for Windows
    Optional        : Visual Studio Code CLI (code)
    Repository      : https://github.com/KikeCorp/powershell-toolbox

    The example configuration uses retention periods of 30 calendar days,
    12 calendar months and 90 calendar days of logs.

    Configure Git and SMB authentication under the account running the
    script. The destination must already exist and be writable.

    This utility does not back up GitHub issues, pull request metadata,
    GitHub secrets, Git LFS objects, ignored untracked files or uncommitted
    submodule changes. Required submodules must be configured separately.

    Backup files and exported settings may contain sensitive information.
    Restrict access to the destination and use independent or offline
    copies where appropriate. SHA256 verification is not authentication.

    Snapshots are not atomic across repositories or working-tree files.
    Recovery logic does not guarantee recovery from every abrupt failure.
    Regular restoration tests are recommended.

.LINK
    https://github.com/KikeCorp/powershell-toolbox
#>
[CmdletBinding()]
param([Parameter(Mandatory)][string]$ConfigPath)

$ErrorActionPreference = 'Stop'
$oldPrompt = $env:GIT_TERMINAL_PROMPT
$oldInteractive = $env:GCM_INTERACTIVE
$env:GIT_TERMINAL_PROMPT = '0'
$env:GCM_INTERACTIVE = 'Never'
$now = Get-Date
$day = $now.ToString('yyyy-MM-dd')
$month = $now.ToString('yyyy-MM')
$stamp = $now.ToString('yyyyMMdd-HHmmss')
$work = Join-Path $env:TEMP ('DevBackup-'+[guid]::NewGuid().ToString('N'))
$payload = Join-Path $work 'Payload'
$stage = $null
$log = $null
$lock = $null
$previous = $null
function GitRun {
    param([string[]]$Arguments)
    & git @Arguments
    if ($LASTEXITCODE -ne 0) {
        throw "Git failed: $($Arguments[0]) ($LASTEXITCODE)"
    }
}
function VerifyFiles($Root) {
    $entries = Get-Content -LiteralPath (Join-Path $Root 'SHA256.json') -Raw | ConvertFrom-Json
    if (!$entries -or @($entries).Count -eq 0) {
        throw "Empty backup manifest: $Root"
    }
    foreach ($entry in $entries) {
        $p = Join-Path $Root $entry.Path
        if ((Get-FileHash -LiteralPath $p -Algorithm SHA256).Hash -ne $entry.Hash) {
            throw "Hash mismatch: $p"
        }
    }
}
try {
    $cfg = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json
    $Destination = [string]$cfg.destination
    $LocalRepo = [string]$cfg.localRepository
    if ([string]::IsNullOrWhiteSpace($Destination) -or !(Test-Path -LiteralPath $Destination -PathType Container)) {
        throw 'Backup destination unavailable'
    }
    foreach ($key in 'dailyDays','monthlyMonths','logDays') {
        if ([string]$cfg.$key -notmatch '^[1-9][0-9]{0,3}$') {
            throw "Invalid retention: $key"
        }
    }
    $repos = @{}
    foreach ($repo in @($cfg.repositories)) {
        $name = [string]$repo.name; $url=[string]$repo.url
        if ($name -notmatch '^[A-Za-z0-9][A-Za-z0-9_-]{0,63}$' -or $name -eq 'local-repository' -or $repos.ContainsKey($name)) {
            throw "Invalid or duplicate repository name: $name"
        }
        if ($url -notmatch '^(https://[^/@]+/|git@[^:]+:|ssh://git@[^/]+/)') {
            throw "Use a credential-free HTTPS or SSH URL for $name"
        }
        $repos[$name] = $url
    }
    if (!$repos.Count) {
        throw 'At least one remote repository is required'
    }
    if ($LocalRepo -and !(Test-Path -LiteralPath $LocalRepo -PathType Container)) {
        throw 'Local repository unavailable'
    }
    Get-Command git -ErrorAction Stop | Out-Null

    # Exclusive SMB file handle; the empty lock file can remain after execution.
    $lockPath = Join-Path $Destination '.backup.lock'
    $lock = [System.IO.File]::Open($lockPath,[System.IO.FileMode]::OpenOrCreate,[System.IO.FileAccess]::ReadWrite,[System.IO.FileShare]::None)
    foreach ($folder in 'Daily','Monthly','Logs') {
        New-Item -ItemType Directory -Force -Path (Join-Path $Destination $folder)|Out-Null
    }
    $log = Join-Path $Destination "Logs\$stamp.log"
    Start-Transcript -Path $log | Out-Null
    # Recover interrupted swaps under the exclusive lock, before remote access.
    $dailyRoot = Join-Path $Destination 'Daily'
    foreach ($candidate in @(Get-ChildItem -LiteralPath $dailyRoot -Force -Directory | Where-Object {$_.Name -match '^\.previous-\d{4}-\d{2}-\d{2}$'})) {
        $recoveryDay = $candidate.Name.Substring(10)
        $parsedDay = [datetime]::MinValue
        if (![datetime]::TryParseExact($recoveryDay,'yyyy-MM-dd',[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::None,[ref]$parsedDay)) {
            continue
        }
        $recoveryDaily = Join-Path $dailyRoot $recoveryDay
        $recoveryPrevious = $candidate.FullName
        Write-Host "[INFO] Recovering interrupted daily swap: $recoveryDay"
        if (!(Test-Path -LiteralPath $recoveryDaily)) {
            VerifyFiles $recoveryPrevious
            Move-Item -LiteralPath $recoveryPrevious -Destination $recoveryDaily
            Write-Host "[RECOVERY] Previous daily restored: $recoveryDay"
        } else {
            try {
                VerifyFiles $recoveryDaily
            } catch {
                VerifyFiles $recoveryPrevious
                $failed = Join-Path $dailyRoot ('.failed-'+[guid]::NewGuid().ToString('N'))
                Move-Item -LiteralPath $recoveryDaily -Destination $failed
                Write-Warning "Corrupted daily quarantined: $failed"
                Move-Item -LiteralPath $recoveryPrevious -Destination $recoveryDaily
                Write-Host "[RECOVERY] Previous daily restored: $recoveryDay"
            }
            if (Test-Path -LiteralPath $recoveryPrevious) {
                Remove-Item -LiteralPath $recoveryPrevious -Recurse -Force
                Write-Host "[RECOVERY] Valid daily retained; previous copy removed: $recoveryDay"
            }
        }
    }
    foreach ($folder in 'Daily','Monthly') {
        foreach ($orphan in @(Get-ChildItem -LiteralPath (Join-Path $Destination $folder) -Force -Directory | Where-Object {$_.Name -like '.partial-*'})) {
            Write-Warning "Orphaned partial backup retained for manual inspection: $($orphan.FullName)"
        }
    }
    New-Item -ItemType Directory -Path $payload -Force|Out-Null
    foreach ($name in $repos.Keys) {
        $mirror = Join-Path $work "$name.git"
        GitRun -Arguments @('clone','--mirror',$repos[$name],$mirror)
        $bundle = Join-Path $payload "$name.bundle"
        GitRun -Arguments @('-C',$mirror,'bundle','create',$bundle,'--all')
        GitRun -Arguments @('-C',$mirror,'bundle','verify','--quiet',$bundle)
        $restore = Join-Path $work "$name-restore.git"
        GitRun -Arguments @('clone','--mirror',$bundle,$restore)
        GitRun -Arguments @('-C',$restore,'fsck','--full')
    }
    if ($LocalRepo) {
        $localBundle = Join-Path $payload 'local-repository.bundle'
        GitRun -Arguments @('-C',$LocalRepo,'bundle','create',$localBundle,'--all','HEAD')
        GitRun -Arguments @('-C',$LocalRepo,'bundle','verify','--quiet',$localBundle)
        # Preserve staged and unstaged tracked changes, plus nonignored untracked files.
        $local = Join-Path $payload 'LocalWork'
        New-Item -ItemType Directory -Path $local|Out-Null
        GitRun -Arguments @('-C',$LocalRepo,'diff','--binary',('--output='+ (Join-Path $local 'unstaged.patch')))
        GitRun -Arguments @('-C',$LocalRepo,'diff','--cached','--binary',('--output='+ (Join-Path $local 'staged.patch')))
        $head = GitRun -Arguments @('-C',$LocalRepo,'rev-parse','HEAD')
        Set-Content -LiteralPath (Join-Path $local 'HEAD.txt') -Value $head
        # Git archive of a temporary index preserves tracked and nonignored untracked files without touching the real index.
        $oldIndex = $env:GIT_INDEX_FILE
        try {
            $env:GIT_INDEX_FILE = Join-Path $work 'snapshot.index'
            GitRun -Arguments @('-C',$LocalRepo,'read-tree','HEAD')
            GitRun -Arguments @('-C',$LocalRepo,'add','-A','--','.')
            $tree = GitRun -Arguments @('-C',$LocalRepo,'write-tree')
            GitRun -Arguments @('-C',$LocalRepo,'archive','--format=zip',('--output='+ (Join-Path $local 'working-tree.zip')),$tree)
        } finally {
            $env:GIT_INDEX_FILE = $oldIndex
        }
    }
    $config = Join-Path $payload 'Configuration'
    New-Item -ItemType Directory -Path $config|Out-Null
    if ($cfg.includeVSCode -eq $true) {
        foreach ($name in 'settings.json','keybindings.json') {
            $src = Join-Path $env:APPDATA "Code\User\$name"
            if (Test-Path -LiteralPath $src) {
                Copy-Item -LiteralPath $src -Destination $config
            }
        }
        & code --list-extensions --show-versions | Set-Content -LiteralPath (Join-Path $config 'extensions.txt')
        if ($LASTEXITCODE -ne 0) {
            throw "VS Code extension export failed ($LASTEXITCODE)"
        }
    }
    # Only known noncredential Git settings, not raw config or credential stores.
    if ($LocalRepo) {
        foreach ($key in 'core.hooksPath','pull.ff','push.default') {
            $v = & git -C $LocalRepo config --local --get $key
            if ($LASTEXITCODE -eq 0) {
                Add-Content -LiteralPath (Join-Path $config 'git-settings.txt') -Value "$key=$v"
            }
        }
    }
    $payload = (Get-Item -LiteralPath $payload).FullName.TrimEnd('\')
    $manifest = @(Get-ChildItem -LiteralPath $payload -Recurse -File | ForEach-Object { @{Path=$_.FullName.Substring($payload.Length+1);Hash=(Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash} })
    ConvertTo-Json -InputObject $manifest -Depth 3 | Set-Content -LiteralPath (Join-Path $payload 'SHA256.json') -Encoding UTF8
    $daily = Join-Path $Destination "Daily\$day"
    $previous = Join-Path $Destination "Daily\.previous-$day"
    $stage = Join-Path $Destination ("Daily\.partial-$stamp-"+[guid]::NewGuid().ToString('N'))
    Copy-Item -LiteralPath $payload -Destination $stage -Recurse
    VerifyFiles $stage
    if (Test-Path -LiteralPath $daily) {
        VerifyFiles $daily
        Move-Item -LiteralPath $daily -Destination $previous
    }
    try {
        Move-Item -LiteralPath $stage -Destination $daily
        $stage = $null
        VerifyFiles $daily
    } catch {
        if (Test-Path -LiteralPath $previous) {
            if (Test-Path -LiteralPath $daily) {
                $failed = Join-Path $Destination ("Daily\.failed-"+[guid]::NewGuid().ToString('N'))
                Move-Item -LiteralPath $daily -Destination $failed
                Write-Warning "Failed daily quarantined: $failed"
            }
            Move-Item -LiteralPath $previous -Destination $daily
            Write-Host "[RECOVERY] Previous daily restored after publication failure: $day"
        }
        throw
    }
    if (Test-Path -LiteralPath $previous) {
        Remove-Item -LiteralPath $previous -Recurse -Force
    }
    Write-Host 'Daily backup published and verified'
    $monthly = Join-Path $Destination "Monthly\$month"
    if (!(Test-Path -LiteralPath $monthly)) {
        $stage = Join-Path $Destination ("Monthly\.partial-$stamp-"+[guid]::NewGuid().ToString('N'))
        Copy-Item -LiteralPath $daily -Destination $stage -Recurse
        VerifyFiles $stage
        Move-Item -LiteralPath $stage -Destination $monthly
        $stage = $null
    }
    VerifyFiles $monthly
    $cutoff = $now.Date.AddDays(1-[int]$cfg.dailyDays).ToString('yyyy-MM-dd')
    $monthCutoff = $now.AddMonths(1-[int]$cfg.monthlyMonths).ToString('yyyy-MM')
    Get-ChildItem -LiteralPath (Join-Path $Destination 'Daily') -Directory | Where-Object {$_.Name -match '^\d{4}-\d{2}-\d{2}$' -and $_.Name -lt $cutoff -and (Test-Path -LiteralPath (Join-Path $_.FullName 'SHA256.json') -PathType Leaf)} | Remove-Item -Recurse -Force
    Get-ChildItem -LiteralPath (Join-Path $Destination 'Monthly') -Directory | Where-Object {$_.Name -match '^\d{4}-\d{2}$' -and $_.Name -lt $monthCutoff -and (Test-Path -LiteralPath (Join-Path $_.FullName 'SHA256.json') -PathType Leaf)} | Remove-Item -Recurse -Force
    $logCutoff = $now.Date.AddDays(1-[int]$cfg.logDays).ToString('yyyyMMdd')
    Get-ChildItem -LiteralPath (Join-Path $Destination 'Logs') -File | Where-Object {$_.Name -match '^\d{8}-\d{6}\.log$' -and $_.Name.Substring(0,8) -lt $logCutoff} | Remove-Item -Force
    Write-Host '[OK] Backup completed'
} catch {
    Write-Host "[ERROR] $_"
    exit 1
} finally {
    if ($stage -and (Test-Path -LiteralPath $stage)) {
        Remove-Item -LiteralPath $stage -Recurse -Force -ErrorAction SilentlyContinue
    }
    if (Test-Path -LiteralPath $work) {
        Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
    }
    if ($log) {
        Stop-Transcript -ErrorAction SilentlyContinue|Out-Null
    }
    if ($lock) {
        $lock.Dispose()
    }
    $env:GIT_TERMINAL_PROMPT = $oldPrompt
    $env:GCM_INTERACTIVE = $oldInteractive
}

exit 0

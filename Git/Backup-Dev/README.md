# Backup-Dev

A Windows PowerShell 5.1 backup utility for Git repositories and optional local development state. Generic edition 1.0.0, derived from a personal v1.2 implementation tested on Windows and SMB. The generic release candidate was manually validated on Windows PowerShell 5.1 and SMB; validate the final formatted script in your own environment before production use.

## Requirements and setup

Install Git for Windows and optionally VS Code (`code` on PATH). Create a dedicated backup destination with restricted access. Configure Git Credential Manager or SSH and Windows Credential Manager for SMB under the account running the script. Never put passwords or tokens in configuration or remote URLs.

Copy `backup.example.json` to `backup.local.json`, edit the destination and repository list, and include each required submodule as a separate remote. Set `localRepository` to an empty string to disable local work backup; set `includeVSCode` to false if not needed. Do not commit the local configuration.

```powershell
Unblock-File .\Backup-Dev.ps1
.\Backup-Dev.ps1 -ConfigPath .\backup.local.json
```

Run against a temporary destination first. The destination must already exist. Exit 0 means success; exit 1 means failure. The exclusive lock file may remain after a run; its open handle, not its existence, controls locking.

## Backup layout

Daily/YYYY-MM-DD contains the latest successful daily snapshot; Monthly/YYYY-MM contains the first successful monthly snapshot. Logs contains transcripts. Default retention is 30 calendar days, 12 calendar months and 90 calendar days including the current period. Old snapshot directories without a manifest are deliberately not purged. Each snapshot contains remote bundles, SHA256.json, optional local-repository.bundle, LocalWork and Configuration. Remote bundles are cloned and checked with git fsck; local bundle is verified. Copies are hash-checked before publication. Interrupted daily swaps are recovered across dates before remote cloning, after configuration validation and lock acquisition. Orphaned .partial and quarantined .failed directories are retained for manual inspection.

## Scheduling

Use Windows Task Scheduler with the same logged-on user, daily at 12:30, limited privileges, start when available, three retries at 15-minute intervals and no parallel instances. Use absolute paths:

```powershell
powershell.exe -NoProfile -NonInteractive -ExecutionPolicy RemoteSigned -File "C:\Dev\Scripts\Backup-Dev.ps1" -ConfigPath "C:\Dev\Scripts\backup.local.json"
```

Test by starting the task manually and checking its exit code and transcript. Missed-run recovery requires an available user session and must be tested separately.

## Restore

Choose a trusted snapshot and verify its hashes before restoring:

```powershell
$backup = 'C:\RestoreSource\2026-12-11'
foreach ($entry in (Get-Content (Join-Path $backup 'SHA256.json') -Raw | ConvertFrom-Json)) {
    if ((Get-FileHash -LiteralPath (Join-Path $backup $entry.Path) -Algorithm SHA256).Hash -ne $entry.Hash) { throw "Hash mismatch: $($entry.Path)" }
}
git clone --mirror "$backup\my-project.bundle" C:\Restore\my-project.git
git -C C:\Restore\my-project.git fsck --full
```

For local work, clone local-repository.bundle into a new directory, checkout the commit in LocalWork/HEAD.txt (detached), apply staged.patch with `git apply --index` and unstaged.patch with `git apply`, skipping empty patches. Extract working-tree.zip separately and copy required untracked files. Check git status. Restore submodules from their separate bundles at the exact gitlink commit recorded by the parent. Restore VS Code settings selectively and review before overwriting existing configuration.

## Limitations

Not a full GitHub account backup: issues, PR metadata, secrets, LFS objects, ignored files and uncommitted submodule work are not included. Git archive can omit export-ignore paths; the temporary index may write objects to the local Git object database. Avoid editing during backup; snapshots are not atomic across repositories or working-tree files. Settings, patches, tracked files and untracked files may contain secrets; restrict and encrypt storage as appropriate. Hashes detect corruption, not malicious replacement of both files and manifest. NAS snapshots or offline copies are recommended for ransomware resilience. No guarantee of recovery after abrupt interruption; test restores regularly. The script and configuration themselves should be backed up separately.

## Validation before deployment

Parse the script with the PowerShell language parser, run twice in a temporary destination, check daily replacement and monthly preservation, test retention with dated dummy directories containing manifests, test exclusive lock, restore bundles and local patches, then test SMB and scheduled execution. See [TESTING.md](TESTING.md) for completed release-candidate tests and remaining checks.

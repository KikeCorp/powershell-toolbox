# Git

PowerShell scripts for Git repository backup, recovery and development workflows.

## Scripts available

### [Backup-Dev](./Backup-Dev/)

Creates portable Git bundle backups from remote repositories and optionally saves local development state, including staged and unstaged changes, untracked files and selected VS Code settings. Supports daily and monthly backup snapshots on local or SMB storage, integrity verification and recovery from interrupted daily publication.

- **Version:** `1.0.0`
- **Requirements:** Windows PowerShell 5.1, Git for Windows and access to a pre-existing backup destination. VS Code is optional. Remote repositories and SMB shares must be accessible using existing credentials.
- **Validation:** Manual tests on Windows PowerShell 5.1 and SMB on 11 December 2026, including backup/restore, SHA256 checks, retention boundaries, local work restoration, recovery scenarios and exclusive locking. Scheduled execution and physical power-loss recovery are not fully validated.
- **Documentation:** [README](./Backup-Dev/README.md) · [Changelog](./Backup-Dev/CHANGELOG.md) · [Manual tests](./Backup-Dev/TESTING.md) · [Example configuration](./Backup-Dev/backup.example.json)

Copy `backup.example.json` to `backup.local.json`, configure the destination and repositories, then run:

```powershell
Set-Location .\Backup-Dev
Unblock-File .\Backup-Dev.ps1
.\Backup-Dev.ps1 -ConfigPath .\backup.local.json
```

This utility does not back up GitHub issues, pull request metadata, Git LFS objects or ignored files. Keep the backup destination secure and perform restoration tests regularly.

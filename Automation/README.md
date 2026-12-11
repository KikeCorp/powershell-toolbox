# Automation

PowerShell scripts for automating repetitive tasks and simplifying everyday workflows.

## Scripts available

### [EpisodeRenamer.ps1](./EpisodeRenamer/EpisodeRenamer.ps1)

Windows Forms application that scans a selected folder and normalizes TV show episode filenames to the `SxxExx` format. Includes preview mode, optional recursive scanning, conflict handling, session-based undo and operation logging.

- **Requirements:** Windows, Windows PowerShell 5.1 or later and .NET Framework with Windows Forms support.
- **Documentation:** [README](./EpisodeRenamer/README.md)

```powershell
Set-Location .\EpisodeRenamer
.\EpisodeRenamer.ps1
```

Review proposed changes in preview mode before applying any renaming operations.

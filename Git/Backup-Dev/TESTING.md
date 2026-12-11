# Manual validation

Release candidates tested on Windows PowerShell 5.1 with Git for Windows and a NAS over SMB on 2026-12-11.

| Scenario | Result |
| --- | --- |
| Syntax and nominal backup | Pass |
| Remote bundle verification and restore with git fsck | Pass |
| Parent repository and separate submodule restore; Hugo build | Pass |
| Staged, unstaged and untracked work restoration | Pass |
| Daily replacement and monthly preservation | Pass |
| Daily, monthly and log retention boundaries | Pass |
| Local exclusive lock | Pass |
| Failed remote clone preserves existing snapshots | Pass |
| RC2 recovery of missing, valid and corrupted daily snapshots | Pass |
| RC2 previous-day recovery and recovery before failed clone | Pass |
| RC2 orphaned partial directories retained | Pass |
| RC2 SMB backup: 26 of 26 manifest entries verified | Pass |
| RC2 SMB exclusive lock, two processes on one client | Pass |

Earlier generic candidate tests were not all repeated on RC2. Interruptions were simulated; no physical power-loss or multi-client SMB test was performed. Final formatted version: PowerShell 5.1 parser check (zero errors) and nominal backup with one remote repository, local work and VS Code export passed. Generic scheduled execution and missed-run recovery remain untested.

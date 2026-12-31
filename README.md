# PowerShell Toolbox

A collection of reusable PowerShell scripts, tools and technical notes.

This repository brings together practical scripts and utilities designed to simplify system administration, automate repetitive tasks and document useful technical operations.

## Contents

The repository is organized around the following topics:

- **[Microsoft 365](./Microsoft365/)**: License inventory, administration and automation tools.
- **[Microsoft Entra ID](./EntraID/)**: Directory roles, privileged access and company branding.
- **[Exchange Server](./ExchangeServer/)**: On-premises log inventory and maintenance.
- **[Exchange Online](./ExchangeOnline/)**: Message tracing, mailbox and calendar permission management, email authentication auditing and reporting.
- **[Git](./Git/)**: Repository backup, recovery and development workflow utilities.
- **[Microsoft Teams](./Teams/)**: Administration and configuration utilities.
- **[Windows](./Windows/)**: Workstation inventory and recovery checks.
- **Windows Server**: System administration and maintenance.
- **Automation**: Reusable scripts and helper functions.

## Featured tools

- [Exchange Online mailbox activity](./ExchangeOnline/Export-EXOMailboxActivity/): last recorded mailbox access, size and item count with CSV and offline HTML reports.
- [Exchange Online message trace](./ExchangeOnline/Export-EXOMessageTrace/): V2 recipient traces and optional events with CSV exports and an offline French HTML report.
- [Entra privileged access report](./EntraID/Export-EntraPrivilegedAccessReport/): read-only directory role inventory with optional PIM, group and user checks.
- [Microsoft 365 license inventory](./Microsoft365/Export-M365LicenseReport/): Graph-based license assignments, service plans, eight CSV files and an offline HTML report.
- [Exchange Online calendar permissions](./ExchangeOnline/Manage-CalendarPermission/): localized primary calendar discovery, French menu, CSV changes and verified readback.
- [Exchange Server log maintenance](./ExchangeServer/Clear-ExchangeDiagnosticLogs/): audit local storage and optionally prune old IIS W3C files with an explicit size cap.
- [BitLocker recovery backup check](./Windows/Test-BitLockerRecoveryBackup/): AD DS and Entra metadata checks, CSV and HTML reports, optional single-protector backup.
- [Teams Phone audit](./Teams/Audit-TeamsPhone/): read-only call flow maps, number, policy and Direct Routing inventory with a French HTML report.
- [Exchange Online mailbox inventory](./ExchangeOnline/Get-ExchangeMailboxInventory.ps1): export mailbox information to CSV.
- [Email Authentication Audit](./ExchangeOnline/Audit-EmailAuthentication/): read-only SPF, DKIM and direct DMARC audit, DKIM key lifecycle inventory, HTML and CSV reports.
- [Entra Company Branding Export](./EntraID/Export-EntraCompanyBranding/): read-only Microsoft Graph export of branding settings, graphical assets, licensing inventory and HTML report.
- [Backup-Dev](./Git/Backup-Dev/): verified Git bundle backups, optional local development state, daily/monthly retention and recovery, with PowerShell 5.1 and SMB support.

## Repository structure

```text
powershell-toolbox/
├── Microsoft365/
├── EntraID/
├── ExchangeServer/
├── ExchangeOnline/
├── Teams/
├── Windows/
├── WindowsServer/
├── Automation/
├── Git/
├── Documentation/
├── .gitignore
└── README.md
```
## Requirements
- Windows PowerShell 5.1 or PowerShell 7+, depending on the script.
- Required modules are documented in each script.
- Appropriate permissions for the operations performed.

## Usage

Each script includes documentation describing its purpose, requirements, parameters and usage examples.
Review scripts before running them and adapt them to your environment.

## Disclaimer
These scripts are provided as-is, without warranty.

Always test scripts in a non-production environment before using them in production.

---
Part of KikeCorp — Notes, systems & technologies.

https://kikecorp.eu/

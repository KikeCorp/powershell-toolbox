# Microsoft Entra ID

PowerShell scripts for Microsoft Entra ID administration, configuration inventory and reporting.

## Scripts available

### [Export-EntraPrivilegedAccessReport.ps1](./Export-EntraPrivilegedAccessReport/Export-EntraPrivilegedAccessReport.ps1)

Read-only directory role inventory with optional PIM schedules, direct group membership and user checks. Eight CSVs and an offline French HTML report.

- **Version:** `1.0.0-rc.1`
- **Requirements:** Windows PowerShell 5.1 or PowerShell 7 with Microsoft.Graph.Authentication and RoleManagement.Read.Directory. See the [README](./Export-EntraPrivilegedAccessReport/README.md) for optional permissions, [tests](./Export-EntraPrivilegedAccessReport/tests/) and [changelog](./Export-EntraPrivilegedAccessReport/CHANGELOG.md).

### [Export-EntraCompanyBranding.ps1](./Export-EntraCompanyBranding/Export-EntraCompanyBranding.ps1)

Performs a read-only export of Microsoft Entra ID Company Branding settings through Microsoft Graph v1.0, including localization profiles, available graphical assets and subscribed license inventory. Generates a standalone HTML report and structured export files for audit and documentation; it is not a validated restoration package.

- **Version:** `1.0.1`
- **Requirements:** Windows PowerShell 5.1 or PowerShell 7.x (PowerShell 7 recommended), Microsoft.Graph.Authentication 2.x or later, a delegated work/school Microsoft Graph connection with `Organization.Read.All` and appropriate Entra permissions.
- **Validation:** Live tenant test completed on 9 December 2026: one branding profile, six graphical assets and no reported collection errors. Additional locales, application-only authentication and restoration have not been validated.
- **Documentation:** [README](./Export-EntraCompanyBranding/README.md) · [PowerShell script](./Export-EntraCompanyBranding/Export-EntraCompanyBranding.ps1)

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser -Force
Connect-MgGraph -Scopes 'Organization.Read.All' -ContextScope Process
Set-Location .\Export-EntraCompanyBranding
.\Export-EntraCompanyBranding.ps1 -CurrentSession -OutputPath .\Exports -OpenReport
```

This tool retrieves Graph-visible configuration and inventory data only. It does not modify branding, restore configuration or establish licensing compliance.

# Export-EntraCompanyBranding

Version 1.0.1 — KikeCorp

Read-only Microsoft Entra ID Company Branding inventory and export using Microsoft Graph v1.0. Intended for audit, documentation and preparation before configuration changes. This is not a tested restoration package.

## Requirements

- Windows PowerShell 5.1 or PowerShell 7.x (PowerShell 7 recommended).
- Microsoft.Graph.Authentication 2.x or later.
- Microsoft Graph Global cloud, delegated work/school account.
- `Organization.Read.All` (consent required), and a signed-in user with sufficient Entra permissions for branding and subscribed SKU inventory. Global Reader is one suitable role; Organizational Branding Administrator covers branding but may not cover licensing inventory.

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser -Force
```

The script uses `Organization.Read.All` for both inventories; it does not request write permissions. Granting consent, if required, is a separate administrative action. The script itself makes only GET requests to Microsoft Graph.

## Usage

Reuse the existing Graph connection:

```powershell
Connect-MgGraph -Scopes 'Organization.Read.All' -ContextScope Process
.\Export-EntraCompanyBranding.ps1 -CurrentSession -OutputPath .\Exports -OpenReport
```

Or connect interactively if not already connected:

```powershell
.\Export-EntraCompanyBranding.ps1 -OutputPath .\Exports -OpenReport
```

Use `-TenantId '<expected tenant GUID>'` to protect against accidental cross-tenant collection. The script rejects a mismatched existing connection; it never silently switches tenants or disconnects an existing session.

## Output

```text
EntraBranding-YYYYMMDD-HHMMSS-xxxxxxxx/
  Report.html
  Summary.json
  SubscribedSkus.json
  Licenses.csv
  ServicePlans.csv
  Localizations.json
  Assets.csv
  ExportLog.csv
  profiles/
    default/
      Branding.json
      backgroundImage.jpg (or .png)
      bannerLogo.png
      headerLogo.png
      squareLogo.png
      squareLogoDark.png
      favicon.png
      customCSS.css (legacy, if configured and retrievable)
    fr-FR/ (example, only if configured)
      Branding.json
      ...
```

The script preserves the actual PNG, JPEG or ICO format identified from the downloaded bytes. Assets are collected independently of their visibility on the sign-in page. SHA256 hashes are recorded in `Assets.csv`. No external CDN fallback or guessed file extensions are used. The HTML embeds exported images and does not load external content or execute scripts. Failed sections or downloads are recorded; a partial export must not be treated as a complete backup. A missing default branding object (Graph HTTP 404) is distinguished from other errors. Default locale IDs `0` and `default` are not counted as additional languages.

`Summary.json` and `Report.html` indicate collection coverage. License counts are based on returned service plan rows, not individual user assignments or a licensing compliance assessment. The report distinguishes absence of matching plan rows from proof of entitlement; refer to the full inventory and Microsoft licensing terms. The scope does not include Conditional Access, authentication methods, SSPR policy, KMSI, External ID custom branding, beta-only themes or other tenant settings.

## Security and limitations

Keep reports and JSON files private: they contain tenant identifiers, license inventory and branding values. Review them before sharing screenshots or publishing examples. No token is intentionally exported. The script does not change branding or restore configuration. CSS is collected only for historical audit if exposed by Graph; no CSS is executed or uploaded.

## Validation status

Version 1.0.1 was successfully tested end-to-end on December 9, 2026, against a live Microsoft 365 Business Basic EEA (no Teams) tenant. The run collected six subscribed SKUs, 51 service plan rows, one default branding profile and six graphical assets, with zero reported collection errors or failed asset downloads. The standalone HTML report was generated successfully. No matching Entra ID Premium plan rows were detected; SharePoint Online Plan 1 was present.

Additional language profiles, application-only authentication, failure scenarios and restoration have not been validated. These results are specific to the tested environment and do not establish licensing entitlement.

## Changelog

### 1.0.1

- Fixed an HTML generation failure caused by the `h` alias for `Get-History`: renamed the HTML encoding helper and updated all call sites.
- Clarified that the collection status refers to Graph-visible data, not successful HTML report generation.
- No changes to Graph endpoints, requested permissions or exported data structure.

## Microsoft documentation

- [Get organizationalBranding](https://learn.microsoft.com/en-us/graph/api/organizationalbranding-get?view=graph-rest-1.0)
- [List localizations](https://learn.microsoft.com/en-us/graph/api/organizationalbranding-list-localizations?view=graph-rest-1.0)
- [Get organizationalBrandingLocalization](https://learn.microsoft.com/en-us/graph/api/organizationalbrandinglocalization-get?view=graph-rest-1.0)
- [List subscribedSkus](https://learn.microsoft.com/en-us/graph/api/subscribedsku-list?view=graph-rest-1.0)
- [Invoke-MgGraphRequest](https://learn.microsoft.com/en-us/powershell/module/microsoft.graph.authentication/invoke-mggraphrequest)

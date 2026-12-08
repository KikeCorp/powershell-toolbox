# Microsoft 365 — Email Authentication Audit

Read-only PowerShell inventory of Exchange Online accepted domains, SPF, DKIM and direct DMARC DNS records, with a tenant-wide DKIM key lifecycle dashboard.

**Version:** `1.0.0-rc.1` (release candidate). On 8 December 2026, all 37 offline assertions passed and this release candidate was executed against a real Microsoft 365 tenant. The pilot covered three custom domains and five DKIM configurations, including three pending rotations and six observed RSA key sizes matching the tenant declarations. Post-switch mail authentication remains to be verified. Do not treat the tool as a compliance certification.

## Features

- Enumerate accepted domains and optionally limit the DNS audit to selected domains.
- Inspect SPF records, duplicates, `all`, a direct Microsoft 365 include and the indicative number of top-level DNS terms.
- Compare published DKIM CNAMEs with the tenant's expected values; distinguish absent records from DNS errors.
- Inspect RSA public key DER (SPKI or PKCS#1), measure modulus size and compare it with the Exchange Online declaration.
- Infer the expected active selector from rotation metadata; flag absent active, inactive and pending keys separately.
- Inventory all DKIM configurations, including Microsoft-managed `onmicrosoft.com` domains and configurations outside the DNS audit scope.
- Review direct DMARC records, policies, alignments, reporting destinations, RFC 9989 test mode and legacy `pct`.
- Export a standalone HTML dashboard and two semicolon-delimited CSV files.

No Exchange Online settings or DNS records are changed. Only local report files are written. No automatic remediation or rotation is performed.

## Requirements

- Windows with `Resolve-DnsName` (DnsClient), Windows PowerShell 5.1 or PowerShell 7.
- `ExchangeOnlineManagement` module and an existing authenticated Exchange Online session.
- RBAC permissions to read `Get-AcceptedDomain` and `Get-DkimSigningConfig`.
- Network access to Exchange Online and an approved DNS resolver.

## Usage

Review the source before execution. Install the Exchange module if necessary:

```powershell
Install-Module ExchangeOnlineManagement -Scope CurrentUser
Connect-ExchangeOnline -UserPrincipalName admin@example.com
```

Run from the script folder:

```powershell
.\Audit-EmailAuthentication.ps1

.\Audit-EmailAuthentication.ps1 `
    -Domain 'example.com','example.net' `
    -DnsServer '1.1.1.1' `
    -OutputPath '.\EmailAuthentication-Audit'

# Add Microsoft-managed accepted domains to the SPF/direct-DMARC DNS scope.
# Their custom DKIM CNAME/key tests remain skipped.
.\Audit-EmailAuthentication.ps1 -IncludeOnMicrosoft

Disconnect-ExchangeOnline -Confirm:$false
```

| Parameter | Default | Description |
| --- | --- | --- |
| `Domain` | All eligible accepted domains | Optional list of accepted domains to audit |
| `DnsServer` | `1.1.1.1` | Resolver for public DNS queries; use one authorized by your organization |
| `OutputPath` | `./EmailAuthentication-Audit` | Local output directory |
| `IncludeOnMicrosoft` | Off | Include managed accepted domains in direct SPF/DMARC checks; skip their custom DKIM DNS checks |

The full DKIM inventory is always exported, independently of the DNS audit filter. It reports tenant-declared sizes, not independently observed DNS keys for out-of-scope configurations.

## Reports

- `EmailAuthentication-<timestamp>.html`: domain overview, tenant-wide lifecycle KPIs, recommendations, details.
- `EmailAuthentication-<timestamp>.csv`: one row per selected accepted domain.
- `DKIM-KeyInventory-<timestamp>.csv`: one row per returned DKIM configuration.

All report text is in English. DNS-derived values are HTML-encoded; formula-like CSV strings are prefixed to reduce spreadsheet formula injection risk. Reports contain real domain names and tenant details; do not commit them to a public repository.

### DKIM interpretation

| Status | Meaning |
| --- | --- |
| `KEYS_2048_READY` | Both custom keys declared and observed at least 2048 bits; expected active selector known, no pending rotation or mismatch |
| `CONFIG_AND_DNS_PRESENT` | Both selector CNAMEs match and RSA key structures are readable; inspect size assessment |
| `INACTIVE_KEY_MISSING` | Active key published; inactive key absent; not proof of a current signing failure |
| `ACTIVE_KEY_MISSING` | Expected active key absent; investigate promptly |
| `PENDING_KEY_MISSING` | Next selector absent during rotation; check publication before the scheduled switch |
| `ROTATION_PENDING` | Expected active and next keys published; rotation date in the future |
| `ACTIVE_DNS_ERROR` / `INACTIVE_DNS_ERROR` | DNS query inconclusive; retry before concluding absence |
| `ACTIVE_CNAME_REVIEW` / `INACTIVE_CNAME_REVIEW` | CNAME missing, mismatched or expected target unknown |
| `ACTIVE_KEY_REVIEW` / `INACTIVE_KEY_REVIEW` | Key revoked, unsupported, malformed or otherwise not confirmed |
| `KEY_SIZE_MISMATCH` | Declared and observed RSA modulus sizes disagree |
| `ACTIVE_SELECTOR_UNKNOWN` | Metadata insufficient to infer the selector |
| `MANAGED_DOMAIN_REVIEW` | Microsoft-managed domain; custom-domain DKIM DNS checks not applicable |
| `DISABLED_IN_EXO` / `NOT_CONFIGURED_IN_EXO` / `EXO_STATUS_REVIEW` | Tenant configuration requires review |

Rotation and size assessment are independent fields: a DNS finding can coexist with a pending rotation. Time comparisons use UTC, treating unspecified `DateTime` values as UTC; ambiguous localized strings are left unknown. Raw dates are retained for review. The expected active selector is an inference, not a measured mail-flow result. `KeyAgeDays` is based on the single tenant-reported `KeyCreationTime`, not the age of both individual keys.

### Example workflow

1. Run the audit and verify both CNAMEs against the tenant.
2. Investigate the expected active selector first; review the inactive selector before rotation.
3. If migrating 1024-bit keys, use an approved change procedure. Microsoft updates one selector per rotation; wait for its scheduled switch (normally 96 hours), check external mail headers, then consider a second rotation.
4. Review DMARC aggregate reports and legitimate senders before increasing enforcement.

## Offline tests

From the script folder:

```powershell
.\tests\Test-AuditEmailAuthentication.ps1
```

The suite parses the script, checks RSA DER fixtures (generated test public keys only), historical/pending/unknown rotation metadata, missing active and inactive keys, size mismatch and Microsoft-managed scope. A mocked Exchange/DNS run also checks the CSV and HTML outputs. It does not need a real tenant or DNS. All 37 assertions passed in the maintainer’s Windows PowerShell environment on 8 December 2026. This is a pilot validation, not a guarantee of behavior in every tenant.

## Known limitations

- No recursive SPF evaluation or complete SPF/DMARC syntax validation.
- No effective DMARC policy discovery by DNS tree walk; `NO_DIRECT_RECORD` is not proof of no policy. No report destination authorization, aggregate-report parsing or message alignment tests.
- No discovery of third-party DKIM selectors or validation of a signature/private key. The RSA parser measures the public modulus and rejects unsupported key types; it is not a full cryptographic validator.
- A DNS snapshot can differ from another resolver or from a message recipient's view. Domains that do not send mail require contextual analysis.
- `KEYS_2048_READY` indicates a configuration snapshot, not an assurance of mail authentication.

## Documentation

- [Microsoft Learn — Configure DKIM](https://learn.microsoft.com/en-us/defender-office-365/email-authentication-dkim-configure)
- [Microsoft Learn — Rotate-DkimSigningConfig](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/rotate-dkimsigningconfig)
- [RFC 7208 — SPF](https://www.rfc-editor.org/rfc/rfc7208)
- [RFC 6376 — DKIM](https://www.rfc-editor.org/rfc/rfc6376)
- [RFC 8301 — DKIM cryptographic algorithm and key usage](https://www.rfc-editor.org/rfc/rfc8301)
- [RFC 9989 — DMARC](https://www.rfc-editor.org/rfc/rfc9989)

French technical articles: [KikeCorp](https://kikecorp.eu/).

See [CHANGELOG.md](CHANGELOG.md). Select the repository license before public distribution; no license is assigned by this kit.

# Changelog

## [1.0.0-rc.1] — 2026-12-08

First public release candidate, tested on a pilot Microsoft 365 tenant.

### Added

- Expected active/inactive selector inference from `RotateOnDate` and before/after metadata.
- Independent rotation state, UTC dates, raw dates, reported key age, declared size assessment.
- RSA public-key modulus size inspection from DNS (SPKI / PKCS#1), size mismatch detection.
- Separate active, inactive and next-key findings; distinguish DNS errors from missing keys.
- Tenant-wide DKIM inventory, including Microsoft-managed domains and out-of-scope configurations.
- HTML overview, lifecycle KPIs, recommendations, collapsible details and a separate inventory CSV.
- Offline regression script and generated public key fixtures.

### Changed

- An absent inactive public key is no longer conflated with an absent active key.
- Managed `onmicrosoft.com` custom CNAME/key checks are skipped rather than treated as generic errors.
- Documentation separates tenant-declared key sizes, observed DNS sizes and real message verification.
- Code is maintained independently from the Hugo article.

### Retained

- Read-only design, direct SPF/DMARC inspection, configurable resolver, domain filter, CSV and HTML output.

### Validation

- Initial audit version executed on a real tenant on 8 December 2026; inactive key absence and subsequent DNS publication after rotation observed.
- All 37 offline assertions passed on 8 December 2026, including mocked HTML and CSV generation.
- Release candidate executed on a real tenant: three custom domains, five DKIM configurations, six matching declared/observed RSA key sizes and three correctly identified pending rotations.
- Post-switch message validation, visual report review and stable release review remain pending.
- No stable `v1.0.0` tag yet.

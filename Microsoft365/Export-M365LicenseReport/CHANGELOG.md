# Changelog

## 1.0.0

- Promote RC2 without changing collection or export logic. Align comment-based help with other KikeCorp scripts and update the HTML version label.
- Add a Get-Help regression test for synopsis, parameters and examples (41 offline checks).
- Verify identical CSV exports from two delegated RC2 runs on Windows PowerShell 5.1 and PowerShell 7. Live group lookups, certificate authentication and large directories remain untested.

## 1.0.0-rc.2

- Target Windows PowerShell 5.1 and PowerShell 7. Use explicit UTF-8 template decoding and escape embedded JSON on both hosts.
- Add product names, offer types and per-product plan totals to CSV 01 and HTML. Normalize assignment timestamps to UTC.
- Separate suspended units, negative balances and informational capacity entries in CSV 07.
- Expand offline coverage to 40 checks.

## 1.0.0-rc.1

- Initial read-only inventory for delegated and app-only contexts.
- Separate tenant capacity, assigned products, source states, plans and collection errors.
- Offline French HTML preview and eight CSV exports. See README for the pilot checklist.

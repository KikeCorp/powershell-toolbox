# Changelog

## 1.0.0

- Promote RC4 with unchanged collection and reporting logic. Update version labels and validation notes.
- Document the delegated PowerShell 7.7.1 test and remaining coverage limits. All eight CSVs matched the previous RC3 snapshot.

## 1.0.0-rc.4

- Summarize all collected active assignments by role and principal type, before truncating HTML previews.
- Separate support visibility gaps from other collection errors and preserve strict failure defaults. Record the PowerShell version in HTML and the returned object.
- Extend offline tests to 50 checks. CSV schemas are unchanged.

## 1.0.0-rc.3

- Check group visibility after a membership 404. Distinguish unresolved Microsoft 365 Support Engineer assignments while retaining all coverage gaps.
- Add optional warning-only return for isolated support gaps. Strict default retained. Add eight offline checks.

## 1.0.0-rc.2

- Normalize catalog keys to strings. Look up missing role definitions by exact ID and cache both successes and failures.
- Preserve assignments and partial status. Distinguish membership errors from empty groups and report available HTTP and Graph codes without raw responses.
- Extend offline tests to 37 checks.

## 1.0.0-rc.1

- Add directory role inventory with optional schedule correlation, direct group membership and user state checks.
- Export eight CSVs, a French offline HTML preview and coverage notes.
- Add offline tests using synthetic Graph responses.

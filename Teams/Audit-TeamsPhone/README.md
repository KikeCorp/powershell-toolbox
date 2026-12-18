# Teams Phone configuration audit

**Version:** `1.0.0-rc.1` · Read-only Microsoft Teams inventory with an offline French HTML report.

## Run

Use a supported PowerShell 7 release (script minimum 7.2, Windows PowerShell 5.1 excluded). Use the [MicrosoftTeams module](https://learn.microsoft.com/en-us/microsoftteams/teams-powershell-install). PowerShell 7.4.19 and MicrosoftTeams 8.1.0 were used for offline checks. No Graph module or stored credentials are required.

Use an interactive account authorized to read users, number assignments, voice applications, dial plans, gateways, routes, PSTN usages, voice routing, calling and emergency policies across the intended scope. Review [Teams roles](https://learn.microsoft.com/en-us/microsoftteams/using-admin-roles) with your administrator. The minimum working role combination has not been verified on a live tenant. Do not grant global admin just to run this report.

From this directory, select the intended tenant at sign-in and use an existing, access-controlled folder outside the repository.

```powershell
Import-Module MicrosoftTeams
Connect-MicrosoftTeams
./Audit-TeamsPhone.ps1 -OutputDirectory 'C:\Reports'
```

`-OutputDirectory` (string, alias `-Dossier`) defaults to the current directory. The script returns a FileInfo for a uniquely named TeamsPhone-*.html. Protect numbers, UPNs, IDs and infrastructure names. Do not commit the report. Remove local copies according to your retention rules.

## Interpret the results

- Match number targets to user and resource account IDs. The voice user view includes User records with a matched target, LineURI or EnterpriseVoiceEnabled. Other account types and scoped reads can leave targets unresolved.
- Compare application instance IDs, attendant menu actions and targets, queue routing, overflow, timeout and no-agent actions. Verify schedules, agent membership and actual destinations in Teams.
- Review calling permissions, emergency notifications and emergency routing definitions. Confirm effective assignments, locations and emergency service arrangements separately.
- Follow Direct Routing dependencies through gateway names, routes, PSTN usages and policies. Exact matches identify configuration references only. Verify effective dial plans, traces and operator routing before changes.

A blank value can mean an unavailable field. No license reconciliation, media quality, live call, SBC health or compliance checks are performed. The snapshot is held in memory. Avoid concurrent changes during pagination. A terminating collection error or duplicate page key stops the run before report creation. Check permissions, connectivity and module version, then rerun the full audit.

## Offline test

Run `./Test-AuditTeamsPhone.ps1` in a fresh PowerShell process. Local stubs cover pagination, empty data, menu targets, HTML escaping, route references, collection failure and duplicate pages. The test removes its own temporary directory. Validate against a pilot tenant before relying on the results.

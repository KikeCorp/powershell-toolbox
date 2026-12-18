# Teams Phone configuration audit

**Version:** `1.0.0-rc.2` · Read-only Microsoft Teams inventory with an offline French HTML report.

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

## Call flow map

The full report includes the map. To skip Direct Routing, policy and dial plan reads, use this optional switch in the same authenticated session.

```powershell
./Audit-TeamsPhone.ps1 -CallFlowsOnly -OutputDirectory 'C:\Reports'
```

This mode needs read access to [numbers](https://learn.microsoft.com/en-us/powershell/module/microsoftteams/get-csphonenumberassignment?view=teams-ps), [users and resource accounts](https://learn.microsoft.com/en-us/powershell/module/microsoftteams/get-csonlineuser?view=teams-ps), [attendants](https://learn.microsoft.com/en-us/powershell/module/microsoftteams/get-csautoattendant?view=teams-ps) and [queues](https://learn.microsoft.com/en-us/powershell/module/microsoftteams/get-cscallqueue?view=teams-ps). It still reads tenant-wide numbers and users within your scope. No additional application registration or Graph expansion is involved.

Follow the linked cards from a resource number through a menu or operator to the next voice app. Configuration and resource IDs are indexed separately from display names. Queue edges show overflow, timeout and no-agent actions when returned. Shared voicemail IDs can identify groups. Unknown targets are left visible.

Match schedules to call flows by ID. Read the AA time zone, enabled state, priority, [complement](https://learn.microsoft.com/en-us/powershell/module/microsoftteams/new-csonlineschedule?view=teams-ps) and fixed ranges together. Times are shown as returned without time zone conversion. Default does not imply a defined opening schedule. The report does not simulate precedence or expand holidays into future years.

Individual users and returned agents are deduplicated by ID within each queue. Group, channel and Shifts references are sources, not proof of effective membership. Opt-in is not availability. Review missing associations, unresolved application IDs, missing targets, self-links and two-way links. Disabled paths are included. A reciprocal reference can be intentional. Longer cycles are not detected automatically. Dynamic directory searches and actual calls are not simulated.

Run `./Test-TeamsCallFlows.ps1` in a fresh PowerShell process for synthetic routing, scheduling, HTML encoding, membership and warning cases. On a pilot tenant, compare counts, two menu branches, a holiday, an out-of-hours case and all three queue exceptions against Teams admin center. Check an actual call separately. No tenant rollback is required. Delete the protected local file when no longer needed.

# Microsoft Teams

PowerShell scripts for Microsoft Teams administration, configuration, reporting and Teams Phone workflows.

## Scripts available

### [Teams Phone audit](./Audit-TeamsPhone/)

Inventory users, numbers, resource accounts, attendants, menus, queues, dial plans, calling and emergency policies and Direct Routing dependencies. The [script](./Audit-TeamsPhone/Audit-TeamsPhone.ps1) generates a confidential French HTML report. Requires PowerShell 7.2 or newer and a MicrosoftTeams session. See the [tool guide](./Audit-TeamsPhone/README.md) for permissions, usage, scope and offline tests.

Use `-CallFlowsOnly` for linked AA/CQ diagrams, resource numbers, schedules, holiday exceptions, agent sources and queue destinations without policy or gateway reads. See the [map guide](./Audit-TeamsPhone/README.md#call-flow-map).

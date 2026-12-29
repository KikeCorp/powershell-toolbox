#Requires -Version 5.1

<#
.SYNOPSIS
    Exports Microsoft Entra directory role assignments and optional PIM eligibility.
.DESCRIPTION
    Reads Microsoft Graph v1.0 using an existing Global session. Writes eight
    CSV files and a standalone French HTML report under the supplied directory.
    No tenant changes. Scope is directory roles only. Review collection gaps first.
.PARAMETER TenantId
    Expected tenant GUID, supplied independently of the current session.
.PARAMETER OutputDirectory
    Existing access-controlled directory for the reports.
.PARAMETER IncludePim
    Read active schedule instances and eligibility. Requires PIM access.
.PARAMETER ExpandGroups
    Include current direct group members. Requires GroupMember.Read.All.
    Graph v1.0 can omit service principals from this collection.
.PARAMETER AllowUnresolvedSupportGroups
    Allow a partial return only for double 404 errors on Microsoft 365 Support
    Engineer groups. CSV 08, the HTML warning and unknown memberships remain.
.PARAMETER CheckUsers
    Read user type, UPN and account state. Requires User.Read.All.
.PARAMETER PreviewRows
    Maximum rows per HTML view. Default 1000. CSV files are not capped.
.EXAMPLE
    .\Export-EntraPrivilegedAccessReport.ps1 -TenantId $tenantId -OutputDirectory C:\Audit

    Inventory current assignments without schedule or member requests.
.EXAMPLE
    .\Export-EntraPrivilegedAccessReport.ps1 -TenantId $tenantId -OutputDirectory C:\Audit -CheckUsers -ExpandGroups -IncludePim

    Add user checks, group members and PIM schedules.
.OUTPUTS
    System.Management.Automation.PSCustomObject
    Report path and counts. Partial runs throw by default.
.NOTES
    Version: 1.0.0-rc.4
    Author: KikeCorp
    Requires Microsoft.Graph.Authentication and RoleManagement.Read.Directory.
    Check consent, delegated roles and licensing in README.md.
    Keep Report.html next to this script. Protect all exports.
.LINK
    https://learn.microsoft.com/en-us/graph/api/rbacapplication-list-roleassignments?view=graph-rest-1.0
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][guid]$TenantId,
    [Parameter(Mandatory)][string]$OutputDirectory,
    [switch]$IncludePim,
    [switch]$ExpandGroups,
    [switch]$CheckUsers,
    [switch]$AllowUnresolvedSupportGroups,
    [ValidateRange(1,10000)][int]$PreviewRows=1000
)
$ErrorActionPreference='Stop'
$context=Get-MgContext
if (!$context -or $TenantId -eq [guid]::Empty -or $context.TenantId -ne $TenantId.ToString() -or
    $context.Environment -ne 'Global' -or $context.AuthType -notin 'Delegated','AppOnly') {
    throw 'Check the tenant, public cloud and Graph connection.'
}
$root=Get-Item -LiteralPath $OutputDirectory
if ($root -isnot [IO.DirectoryInfo]) { throw 'Expected an existing private directory.' }
$started=[datetime]::UtcNow
$folder=Join-Path $root.FullName ('EntraRoles-'+$started.ToString('yyyyMMdd-HHmmss')+'-'+[guid]::NewGuid().ToString('N'))
$template=Get-Content -LiteralPath (Join-Path $PSScriptRoot 'Report.html') -Raw -Encoding UTF8
if (!$template.Contains('<!--DATA-->')) { throw 'Invalid report template.' }
[void][IO.Directory]::CreateDirectory($folder)
$fields='Role;RoleId;DirectoryScope;AppScope;PrincipalType;PrincipalId;Principal;AssignmentId;AssignmentType;MemberType;StartUtc;EndUtc;Duration'
$schemas=[ordered]@{
    '01-RoleDefinitions'='Role;RoleId;BuiltIn;Enabled;TemplateId'
    '02-ActiveAssignments'=$fields
    '03-EligibleAssignments'=$fields
    '04-GroupAssignments'='Access;Role;RoleId;DirectoryScope;AppScope;GroupId;Group;MemberId;MemberType;Member;Status;AssignmentId'
    '05-PrivilegedUsers'='UserId;UPN;Name;UserType;AccountEnabled;ActivePaths;EligiblePaths;ActiveRoles;EligibleRoles'
    '06-ServicePrincipals'='PrincipalId;Name;Access;Role;RoleId;DirectoryScope;AppScope;ViaGroupId;AssignmentId'
    '07-Review'='Reason;ObjectId;Detail'
    '08-CollectionErrors'='Stage;ObjectId;Reason'
}
$tables=[ordered]@{}
$writers=@{}
$groups=@{}
$supportRoleId='00cf5c54-4693-4f59-a0ac-ab79ef0a974d'
$supportGaps=@{}
$roleSummary=@{}
$users=@{}
$roles=@{}
$schedules=@{}
$graph='https://graph.microsoft.com/v1.0'
function Write-Row {
    param([int]$Number,[AllowEmptyCollection()][object[]]$Values)
    $table=$tables["$Number"]
    if ($Values.Count -ne $table.Columns.Count) { throw "Invalid row width for $Number" }
    $line=[Text.StringBuilder]::new()
    for ($i=0;$i -lt $Values.Count;$i++) {
        $str=[string]$Values[$i]
        if ($Values[$i] -is [string] -and $str -match '^[\s\p{Cf}]*[=+@-]') { $str="'"+$str }
        if ($i) { [void]$line.Append(';') }
        [void]$line.Append('"').Append($str.Replace('"','""')).Append('"')
    }
    $writers[$Number].WriteLine($line.ToString())
    if ($table.Count -lt $PreviewRows) { $table.Rows.Add($Values) }
    $table.Count++
}
function Add-Issue($Stage,$ObjectId,$Reason) {
    Write-Row 8 @($Stage,$ObjectId,$Reason)
}
function Get-FailureCode($Record) {
    # Never export Graph bodies, URLs, headers, tokens or exception messages.
    $status=[string]$Record.Exception.Response.StatusCode.value__
    if (!$status) { $status=[string]$Record.Exception.Response.StatusCode }
    if (!$status) { $status=[string]$Record.Exception.StatusCode }
    $raw=[string]$Record.ErrorDetails.Message + ' ' + [string]$Record.Exception.Message
    if ($status -notmatch '^[45]\d\d$' -and $raw -match '(?i)(?:HTTP(?:/\d(?:\.\d)?)?|status(?: code)?[: ]*)\s+([45]\d\d)\b') { $status=$Matches[1] }
    $items=@()
    if ($status -match '^[45]\d\d$') { $items+="HTTP $status" }
    if ($raw -match '"code"\s*:\s*"([a-zA-Z][a-zA-Z0-9_.-]{0,80})"') { $items+="Graph $($Matches[1])" }
    if ($Record.Exception.Message -in 'Unexpected Graph URL.','Invalid Graph response.','Repeated page.','Missing collection.','Invalid role response.') {
        $items+=$Record.Exception.Message
    }
    if (!$items.Count) { $items+=$Record.Exception.GetType().Name }
    $items -join ' / '
}
function Get-GraphData([string]$Uri) {
    if (!$Uri.StartsWith("$graph/",[StringComparison]::Ordinal)) { throw 'Unexpected Graph URL.' }
    for ($attempt=0;$attempt -lt 3;$attempt++) {
        try {
            $data=Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType Hashtable -ErrorAction Stop
            if ($data -isnot [Collections.IDictionary]) { throw 'Invalid Graph response.' }
            return $data
        } catch {
            $response=$_.Exception.Response
            $code=[int]$response.StatusCode
            if (!$code) { $code=[int]$_.Exception.StatusCode }
            if ($attempt -ge 2 -or $code -notin 429,502,503,504) { throw }
            $seconds=[math]::Pow(2,$attempt+1)
            $retry=$response.Headers.RetryAfter
            if ($null -ne $retry.Delta) { $seconds=[math]::Ceiling($retry.Delta.TotalSeconds) }
            elseif ($retry.Date) { $seconds=[math]::Ceiling(($retry.Date-[datetimeoffset]::UtcNow).TotalSeconds) }
            if ($seconds -gt 300) { throw }
            Start-Sleep -Seconds ([math]::Max(1.0,$seconds))
        }
    }
}
function Get-GraphList([string]$Uri) {
    $urls=[Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    while ($Uri) {
        if (!$urls.Add($Uri)) { throw 'Repeated page.' }
        $page=Get-GraphData $Uri
        if (!$page.Contains('value') -or $null -eq $page.value) { throw 'Missing collection.' }
        foreach ($record in $page.value) { $record }
        $Uri=[string]$page.'@odata.nextLink'
    }
}
function Read-Collection($Path,$Stage,$Key) {
    try { Get-GraphList "$graph/$Path" }
    catch { Add-Issue $Stage $Key ("Collection incomplete: " + (Get-FailureCode $_)) }
}
function Format-Utc($Value) {
    if ($null -eq $Value) { return '' }
    if ($Value -is [datetime]) {
        if ($Value.Kind -eq 'Unspecified') { $Value=[datetime]::SpecifyKind($Value,'Utc') }
        return $Value.ToUniversalTime().ToString('o')
    }
    if ($Value -is [datetimeoffset]) { return $Value.UtcDateTime.ToString('o') }
    [datetimeoffset]::Parse($Value,[cultureinfo]::InvariantCulture,[Globalization.DateTimeStyles]::AssumeUniversal).UtcDateTime.ToString('o')
}
function Get-Kind($Object) {
    $kind=([string]$Object.'@odata.type') -replace '^#?microsoft\.graph\.',''
    if ($kind) { return $kind }
    'Unknown'
}
function Add-Principal($Object,$ViaGroup) {
    $key=[string]$Object.id
    $kind=Get-Kind $Object
    if (!$key) { Add-Issue Principal $assignment.id 'Missing ID'; return }
    if ($kind -eq 'servicePrincipal') {
        Write-Row 6 @($key,$Object.displayName,$access,$label,$rid,$scope,$appScope,$ViaGroup,$assignment.id)
        return
    }
    if ($kind -ne 'user') { Add-Issue Principal $key "Unsupported or unknown type: $kind"; return }
    if (!$users.ContainsKey($key)) {
        $profile=@{Name=$Object.displayName;UPN=$Object.userPrincipalName;Type='NotCollected';Enabled='NotCollected'
            Active=[Collections.Generic.List[string]]::new();Eligible=[Collections.Generic.List[string]]::new()}
        $users[$key]=$profile
        if ($CheckUsers) {
            $profile.Type='Unknown'
            $profile.Enabled='Unknown'
            try {
                $uid=[guid]$key
                $u=Get-GraphData "$graph/users/${uid}?`$select=id,displayName,userPrincipalName,userType,accountEnabled"
                if ($u.id -ne $key) { throw 'User mismatch' }
                $profile.Name=$u.displayName
                $profile.UPN=$u.userPrincipalName
                if ($u.userType) { $profile.Type=$u.userType }
                if ($u.accountEnabled -is [bool]) { $profile.Enabled=[string]$u.accountEnabled }
                if ($profile.Enabled -eq 'Unknown' -or $profile.Type -eq 'Unknown') { throw 'Missing user properties' }
            } catch { Add-Issue Users $key 'Account data unavailable or incomplete.' }
        }
        if ($profile.Enabled -eq 'False') { Write-Row 7 @('DisabledUser',$key,'Review assignment and eligibility') }
        if ($profile.Type -eq 'Guest') { Write-Row 7 @('GuestUser',$key,'Verify sponsor and scope') }
    }
    $users[$key][$access].Add($label)
}
function Register-Role($Role) {
    $id=[string]$Role.id
    $roles[$id]=[string]$Role.displayName
    Write-Row 1 @($Role.displayName,$id,$Role.isBuiltIn,$Role.isEnabled,$Role.templateId)
}
function Resolve-Role([string]$Id) {
    # Check the canonical ID, never infer a name from a similar ID or role title.
    if (!$roles.ContainsKey($Id)) {
        try {
            $guid=[guid]$Id
            $role=Get-GraphData "$graph/roleManagement/directory/roleDefinitions/$guid"
            if ([string]$role.id -ne $Id -or !$role.displayName) { throw 'Invalid role response.' }
            Register-Role $role
            Write-Row 7 @('RoleResolvedById',$Id,'Definition recovered by direct lookup')
        } catch {
            $roles[$Id]=$Id
            Add-Issue Roles $Id ("Definition absent from catalog. Lookup failed: " + (Get-FailureCode $_))
        }
    }
    $roles[$Id]
}
function Write-Assignment($assignment,$access) {
    $key=[string]$assignment.principalId
    $rid=[string]$assignment.roleDefinitionId
    $scope=[string]$assignment.directoryScopeId
    $appScope=[string]$assignment.appScopeId
    $label=Resolve-Role $rid
    if (!$assignment.id -or !$key -or (!$scope -and !$appScope)) { Add-Issue Assignment $assignment.id 'Missing identity or scope' }
    $obj=$assignment.principal
    if (!$obj -or $obj.id -ne $key) {
        Add-Issue Principal $key 'Expanded principal unavailable or inconsistent'
        $obj=@{id=$key}
    }
    $kind=Get-Kind $obj
    $number=2
    $schedule=$null
    $duration='NotCollected'
    $type='Unknown'
    $member='Unknown'
    $start=''
    $end=''
    if ($access -eq 'Eligible') {
        $number=3
        $schedule=$assignment
        $type='Eligible'
    } elseif ($IncludePim) {
        $schedule=$schedules[[string]$assignment.id]
        if ($schedule -and ($schedule.principalId -ne $key -or $schedule.roleDefinitionId -ne $rid -or
            [string]$schedule.directoryScopeId -ne $scope -or [string]$schedule.appScopeId -ne $appScope)) {
            Add-Issue Schedule $assignment.id 'Scope or identity mismatch'
            $schedule=$null
        }
        if (!$schedule) {
            $duration='Unknown'
            Write-Row 7 @('UnmatchedSchedule',$assignment.id,'Duration unknown')
        } else { $type=$schedule.assignmentType }
    }
    if ($schedule) {
        $member=$schedule.memberType
        $duration='Unknown'
        try {
            $start=Format-Utc $schedule.startDateTime
            if (!$schedule.Contains('endDateTime') -or ($null -ne $schedule.endDateTime -and ![string]$schedule.endDateTime)) { throw 'Missing end' }
            $end=Format-Utc $schedule.endDateTime
            if ($end) { $duration='TimeBound' }
            elseif ($type -ne 'Activated') { $duration='NoExpiry'; Write-Row 7 @('NoExpiry',$assignment.id,$access) }
            else { throw 'Missing activation end' }
        } catch { Add-Issue Schedule $assignment.id 'Missing or invalid timing data' }
    }
    # Aggregate before preview truncation. Group expansion must not multiply grants.
    if ($access -eq 'Active') {
        if (!$roleSummary.ContainsKey($rid)) {
            $roleSummary[$rid]=@{RoleId=$rid;Role=$label;Users=0;Groups=0;Apps=0;Other=0;Total=0}
        }
        $summary=$roleSummary[$rid]
        $summary.Total++
        switch ($kind) {
            'user' { $summary.Users++ }
            'group' { $summary.Groups++ }
            'servicePrincipal' { $summary.Apps++ }
            default { $summary.Other++ }
        }
    }
    Write-Row $number @($label,$rid,$scope,$appScope,$kind,$key,$obj.displayName,$assignment.id,$type,$member,$start,$end,$duration)
    if ($kind -ne 'group') { Add-Principal $obj ''; return }
    if (!$groups.ContainsKey($key)) {
        $result=@{State='NotCollected';Members=@()}
        $groups[$key]=$result
        if ($ExpandGroups) {
            try {
                $gid=[guid]$key
                $result.Members=@(Get-GraphList "$graph/groups/$gid/members")
                $result.State='NoMembersReturned'
            } catch {
                $result.State='Unknown'
                $result.Failure=Get-FailureCode $_
                if ($result.Failure -match '^HTTP 404\b') {
                    try {
                        $null=Get-GraphData "$graph/groups/${gid}?`$select=id"
                    } catch {
                        $lookup=Get-FailureCode $_
                        $result.Failure+=". Group lookup: $lookup"
                        $result.Double404=$lookup -match '^HTTP 404\b'
                    }
                }
            }
            Write-Row 7 @('GroupCoverage',$key,'Direct members only. Graph v1.0 may omit service principals.')
        }
    }
    $g=$groups[$key]
    # Classify each assignment separately: one group can have multiple roles.
    $status=$g.State
    if ($status -eq 'Unknown') {
        if ($g.Double404 -and $rid -eq $supportRoleId -and $roles[$rid] -ne $rid) {
            $status='SupportGroupUnresolved'
            if (!$supportGaps.ContainsKey($key)) {
                $supportGaps[$key]=$true
                Add-Issue SupportMembers $key $g.Failure
                Write-Row 7 @('SupportGroupUnresolved',$key,'Check support cases and Entra audit logs. External origin unverified. Members unknown.')
            }
        } elseif (!$g.Reported) {
            $g.Reported=$true
            Add-Issue Members $key ("Group membership incomplete: " + $g.Failure)
        }
    }
    $prefix=@($access,$label,$rid,$scope,$appScope,$key,$obj.displayName)
    if (!$g.Members.Count) { Write-Row 4 ($prefix+@('','','',$status,$assignment.id)) }
    foreach ($m in $g.Members) {
        Write-Row 4 ($prefix+@($m.id,(Get-Kind $m),$m.displayName,'DirectMember',$assignment.id))
        Add-Principal $m $key
    }
}
try {
    $n=0
    foreach ($key in $schemas.Keys) {
        $n++
        $tables["$n"]=@{Columns=$schemas[$key].Split(';');Rows=[Collections.Generic.List[object]]::new();Count=0}
        $writers[$n]=[IO.StreamWriter]::new((Join-Path $folder "$key.csv"),$false,[Text.UTF8Encoding]::new($true))
        $writers[$n].WriteLine($schemas[$key])
    }
    if (!$IncludePim) { Write-Row 7 @('PimNotCollected','','Schedules and eligibility were not requested') }
    if (!$ExpandGroups) { Write-Row 7 @('MembersNotCollected','','Group assignments only') }
    if (!$CheckUsers) { Write-Row 7 @('UsersNotChecked','','User status was not requested') }
    $base='roleManagement/directory'
    foreach ($r in (Read-Collection "$base/roleDefinitions" Definitions $TenantId)) {
        if (!$r.id -or !$r.displayName) { Add-Issue Definitions $r.id 'Invalid definition'; continue }
        Register-Role $r
    }
    if (!$roles.Count) { Add-Issue Definitions $TenantId 'Empty role catalog' }
    if ($IncludePim) {
        foreach ($s in (Read-Collection "$base/roleAssignmentScheduleInstances" Schedules $TenantId)) {
            $origin=[string]$s.roleAssignmentOriginId
            if (!$origin) { Add-Issue Schedules $s.id 'Missing roleAssignmentOriginId'; continue }
            if ($schedules.ContainsKey($origin)) {
                $schedules[$origin]=$null
                Add-Issue Schedules $origin 'Ambiguous schedule'
            } else { $schedules[$origin]=$s }
        }
    }
    foreach ($a in (Read-Collection "$base/roleAssignments?`$expand=principal" Active $TenantId)) {
        Write-Assignment $a Active
    }
    if ($IncludePim) {
        foreach ($a in (Read-Collection "$base/roleEligibilityScheduleInstances?`$expand=principal" Eligibility $TenantId)) {
            Write-Assignment $a Eligible
        }
    }
    foreach ($id in $users.Keys) {
        $p=$users[$id]
        Write-Row 5 @($id,$p.UPN,$p.Name,$p.Type,$p.Enabled,$p.Active.Count,$p.Eligible.Count,
            (($p.Active | Sort-Object -Unique) -join ' | '),(($p.Eligible | Sort-Object -Unique) -join ' | '))
    }
} finally { foreach ($writer in $writers.Values) { $writer.Dispose() } }
$runtime=$PSVersionTable.PSVersion.ToString()
$otherErrors=$tables['8'].Count-$supportGaps.Count
$payload=@{Runtime=$runtime;OtherErrors=$otherErrors;RoleSummary=@($roleSummary.Values | Sort-Object Role,RoleId)
    Tenant=$TenantId.ToString();UTC=$started.ToString('o');Mode=[string]$context.AuthType
    SupportGaps=$supportGaps.Count;Pim=[bool]$IncludePim;Groups=[bool]$ExpandGroups;Users=[bool]$CheckUsers;Tables=$tables}
$json=ConvertTo-Json -InputObject $payload -Depth 9 -Compress
$json=$json.Replace('&','\u0026').Replace('<','\u003c').Replace('>','\u003e')
$path=Join-Path $folder 'Entra-PrivilegedAccessReport.html'
[IO.File]::WriteAllText($path,$template.Replace('<!--DATA-->',$json),[Text.UTF8Encoding]::new($false))
[pscustomobject]@{Report=$path;PowerShellVersion=$runtime;OtherErrors=$otherErrors;Active=$tables['2'].Count;Users=$users.Count;CollectionErrors=$tables['8'].Count;UnresolvedSupportGroups=$supportGaps.Count;Partial=($tables['8'].Count -gt 0)}
if ($supportGaps.Count) {
    Write-Warning "Partial report: $($supportGaps.Count) unresolved support group(s). Check CSV 04, 07 and 08."
}
if ($tables['8'].Count -and !($AllowUnresolvedSupportGroups -and $tables['8'].Count -eq $supportGaps.Count)) { throw "Incomplete collection. See 08-CollectionErrors.csv in $folder" }

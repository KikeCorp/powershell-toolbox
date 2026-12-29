#Requires -Version 5.1
param([string]$KeepSample)
$ErrorActionPreference='Stop'
$tool=Join-Path (Split-Path $PSScriptRoot) 'Export-EntraPrivilegedAccessReport.ps1'
$test=@{Count=0;Mode='Delegated';Case='Full';Groups=0;Profiles=0;Calls=0}
$missingRole=[guid]::NewGuid().ToString()
$tenant=[guid]::NewGuid().ToString()
function New-ObjectStub($Type,$Name) {
    @{id=[guid]::NewGuid().ToString();displayName=$Name;'@odata.type'="#microsoft.graph.$Type"}
}
$person=New-ObjectStub user 'Camille'
$team=New-ObjectStub group 'Support'
$sp=New-ObjectStub servicePrincipal '=Demo</script>'
function New-Link($Id,$Principal,$Scope='/') {
    @{id=$Id;principal=$Principal;principalId=$Principal.id;directoryScopeId=$Scope;roleDefinitionId=$(if ($test.Case -like 'Role*') { $missingRole } else { 'role1' })
        assignmentType='Assigned';memberType='Direct';startDateTime='2026-01-01T10:00:00+01:00';endDateTime=$null}
}
function Get-MgContext { @{TenantId=$tenant;Environment='Global';AuthType=$test.Mode} }
function Invoke-MgGraphRequest($Method,$Uri,$OutputType,$ErrorAction) {
    $test.Calls++
    if ($Method -ne 'GET' -or !$Uri.StartsWith('https://graph.microsoft.com/v1.0/')) { $test.Unsafe=$true; throw 'Unexpected request' }
    $supportId='00cf5c54-4693-4f59-a0ac-ab79ef0a974d'
    switch -Wildcard ($Uri) {
        '*/roleDefinitions/*' {
            if ($Uri.EndsWith($supportId)) { return @{id=$supportId;displayName='Microsoft 365 Support Engineer'} }
            $test.Lookups++
            if ($test.Case -eq 'Role404') { throw 'HTTP/1.1 404 {"error":{"code":"Request_ResourceNotFound","message":"private-data"}}' }
            if ($test.Case -eq 'RoleMismatch') { return @{id='wrong';displayName='Wrong'} }
            return @{id=$missingRole;displayName='Recovered'}
        }
        '*/roleDefinitions' {
            $next='https://graph.microsoft.com/v1.0/page2'
            if ($test.Case -eq 'BadHost') { $next='https://example.invalid/page2' }
            return @{value=@(@{id='role1';displayName='Helpdesk';isBuiltIn=$false;isEnabled=$true});'@odata.nextLink'=$next}
        }
        '*/page2' { return @{value=@(@{id='role2';displayName='Reader';isBuiltIn=$true})} }
        '*/roleAssignments[?]*' {
            if ($test.Case -eq 'Missing') { return @{} }
            if ($test.Case -like 'Support*') {
                $link=New-Link F $team
                $link.roleDefinitionId=$supportId
                if ($test.Case -eq 'SupportMixed') { return @{value=@($link,(New-Link G $team))} }
                return @{value=@($link)}
            }
            return @{value=@((New-Link A $person '/administrativeUnits/unit1'),(New-Link B $team),(New-Link C $sp))}
        }
        '*/roleAssignmentScheduleInstances' {
            $s=New-Link one $person '/administrativeUnits/unit1'
            $s.roleAssignmentOriginId='A'
            $s.assignmentType='Activated'
            $s.endDateTime='2026-01-01T11:00:00+01:00'
            if ($test.Case -eq 'Mismatch') { $s.directoryScopeId='/' }
            $b=New-Link two $team
            $b.roleAssignmentOriginId='B'
            return @{value=@($s,$b)}
        }
        '*/roleEligibilityScheduleInstances?*' {
            if ($test.Case -eq 'Denied') { throw 'Mock 403' }
            return @{value=@((New-Link E $team))}
        }
        '*/members' {
            $test.Groups++
            if ($test.Case -eq 'Support403') { throw 'HTTP/1.1 403' }
            if ($test.Case -like 'Support*') { throw 'HTTP/1.1 404' }
            if ($test.Case -eq 'Members') { throw 'HTTP/1.1 403 {"error":{"code":"Authorization_RequestDenied","message":"private-data"}}' }
            if ($test.Case -eq 'Empty') { return @{value=@()} }
            return @{value=@($person)}
        }
        '*/users/*' {
            $test.Profiles++
            return @{id=$person.id;displayName='Camille';userType='Guest';accountEnabled=$false;userPrincipalName='camille@example.invalid'}
        }
        '*/groups/*' {
            if ($test.Case -eq 'SupportLocal') { return @{id=$team.id} }
            throw 'HTTP/1.1 404'
        }
        default { throw 'Unexpected URI' }
    }
}
function Assert-True($Ok,$Label) {
    if (!$Ok) { throw "FAILED $Label" }
    $test.Count++
    Write-Host "PASS $Label"
}
function Read-Payload {
    $source=Get-Content $result.Report -Raw -Encoding UTF8
    $dataBlock=[regex]::Match($source,'id="data">(.+?)</script>')
    ConvertFrom-Json -InputObject $dataBlock.Groups[1].Value
}
function Read-Rows($Index) {
    $file=Get-ChildItem (Split-Path $result.Report) -Filter "0$Index-*.csv"
    Import-Csv -LiteralPath $file.FullName -Delimiter ';'
}
$temp=[IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString('N'))))
$params=@{OutputDirectory=$temp.FullName;TenantId=$tenant}
try {
    Assert-True ((Get-Help $tool -Full).Synopsis -like '*Entra*') 'help'
    try { & $tool -TenantId ([guid]::NewGuid()) -OutputDirectory $temp.FullName } catch { $rejected=$_.Exception.Message -like 'Check the tenant*' }
    Assert-True ($rejected -and !$test.Calls) 'tenant mismatch'
    $result=& $tool @params -IncludePim -ExpandGroups -CheckUsers
    Assert-True (@(Read-Rows 1).Count -eq 2) 'pagination'
    $active=@(Read-Rows 2)
    Assert-True ($active.Count -eq 3) 'active assignments'
    Assert-True ($active[0].DirectoryScope -eq '/administrativeUnits/unit1') 'scope'
    Assert-True ($active[0].AssignmentType -eq 'Activated' -and $active[0].Duration -eq 'TimeBound') 'activation'
    Assert-True ($active[0].EndUtc -like '2026-01-01T10:00:00*Z') 'UTC'
    Assert-True ($active[1].Duration -eq 'NoExpiry') 'explicit null expiry'
    Assert-True ($active[2].Duration -eq 'Unknown') 'unmatched'
    Assert-True ((Read-Rows 3).AssignmentType -eq 'Eligible') 'eligibility'
    Assert-True (@(Read-Rows 4).Count -eq 2 -and $test.Groups -eq 1) 'group cache'
    $u=Read-Rows 5
    Assert-True ($result.Users -eq 1 -and $test.Profiles -eq 1) 'distinct user'
    Assert-True ($u.ActivePaths -eq 2 -and $u.EligiblePaths -eq 1) 'separate paths'
    Assert-True ((Read-Rows 6).Name.StartsWith("'=")) 'CSV formula guard'
    $reasons=(Read-Rows 7).Reason
    Assert-True ('GuestUser' -in $reasons -and 'DisabledUser' -in $reasons) 'user review'
    Assert-True (@(Read-Rows 8).Count -eq 0) 'complete'
    $html=Get-Content $result.Report -Raw -Encoding UTF8
    Assert-True (!$html.Contains('=Demo</script>')) 'HTML escaping'
    $snapshot=Read-Payload
    Assert-True ($snapshot.Runtime -eq $PSVersionTable.PSVersion.ToString()) 'runtime recorded'
    $row=$snapshot.RoleSummary[0]
    Assert-True ($row.Total -eq 3 -and $row.Users -eq 1 -and $row.Groups -eq 1 -and $row.Apps -eq 1) 'active only by principal kind'
    if ($KeepSample) { Copy-Item $result.Report $KeepSample }
    $test.Mode='AppOnly'
    $test.Calls=0
    $result=& $tool @params -PreviewRows 1
    Assert-True ((Read-Payload).RoleSummary[0].Total -eq 3) 'rollup ignores preview cap'
    Assert-True ($test.Calls -eq 3 -and $result.Active -eq 3) 'basic app-only and preview'
    Assert-True ((Read-Rows 4).Status -eq 'NotCollected') 'no group lookup'
    Assert-True ((Read-Rows 5).AccountEnabled -eq 'NotCollected') 'no user lookup'
    $test.Case='Empty'
    $result=& $tool @params -ExpandGroups
    Assert-True ((Read-Rows 4).Status -eq 'NoMembersReturned') 'empty group is not an error'
    $test.Case='RoleRecovered'
    $test.Lookups=0
    $result=& $tool @params
    Assert-True ($test.Lookups -eq 1 -and @(Read-Rows 1).Count -eq 3) 'cache direct lookup and catalog recovery'
    Assert-True (@((Read-Rows 2) | Where-Object Role -eq 'Recovered').Count -eq 3) 'all assignment labels recovered'
    foreach ($case in 'Denied','Members','BadHost','Mismatch','Missing','Role404','RoleMismatch') {
        $test.Lookups=0
        $test.Case=$case
        $partial=$false
        $out=[Collections.Generic.List[object]]::new()
        try { & $tool @params -IncludePim -ExpandGroups | ForEach-Object { $out.Add($_) } }
        catch { $partial=$_.Exception.Message -like 'Incomplete collection*' }
        $result=$out[0]
        Assert-True ($partial -and @(Read-Rows 8).Count -gt 0) "partial $case"
        if ($case -eq 'Role404') {
            Assert-True ($test.Lookups -eq 1 -and @(Read-Rows 8).Count -eq 1) 'single failure per missing role'
            Assert-True ((Read-Rows 8).Reason -like '*404*Request_ResourceNotFound*') 'role diagnostics'
            Assert-True (@(Read-Rows 2).Count -eq 3 -and (Read-Rows 2)[0].Role -eq $missingRole) 'preserve unresolved assignments'
        }
        if ($case -eq 'Members') {
            Assert-True ((Read-Rows 8).Reason -like '*403*Authorization_RequestDenied*') 'group diagnostics'
            Assert-True ((Read-Rows 4)[0].Status -eq 'Unknown') 'failed group is not empty'
            Assert-True (!(Get-Content $result.Report -Raw).Contains('private-data')) 'raw message excluded'
        }
    }
    $test.Case='Support'
    $result=& $tool @params -ExpandGroups -AllowUnresolvedSupportGroups
    Assert-True ($result.Partial -and $result.UnresolvedSupportGroups -eq 1) 'support exception stays partial'
    Assert-True ((Read-Rows 4).Status -eq 'SupportGroupUnresolved') 'unknown support membership'
    Assert-True ($result.OtherErrors -eq 0 -and (Read-Payload).RoleSummary[0].Groups -eq 1) 'support-only coverage'
    Assert-True ((Read-Rows 8).Stage -eq 'SupportMembers') 'support gap retained'
    Assert-True ($result.Active -eq 1 -and $result.Users -eq 0) 'preserve group without inventing users'
    foreach ($case in 'Support','SupportLocal','Support403','SupportMixed') {
        $test.Case=$case
        $blocked=$false
        $allow=$case -ne 'Support'
        $capture=[Collections.Generic.List[object]]::new()
        try { & $tool @params -ExpandGroups -AllowUnresolvedSupportGroups:$allow | ForEach-Object { $capture.Add($_) } }
        catch { $blocked=$_.Exception.Message -like 'Incomplete collection*' }
        if ($case -eq 'SupportMixed') {
            Assert-True ($capture[0].OtherErrors -eq 1 -and $capture[0].UnresolvedSupportGroups -eq 1) 'mixed failures separated'
        }
        Assert-True $blocked "strict or unrelated failure $case"
    }
    Assert-True (!$test.Unsafe) 'GET and URL boundary'
    Write-Host "$($test.Count) checks passed"
} finally { $temp.Delete($true) }

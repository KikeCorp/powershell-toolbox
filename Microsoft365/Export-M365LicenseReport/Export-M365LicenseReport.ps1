#requires -Version 7.4
<#
.SYNOPSIS
Create eight CSV inventories and a French offline Microsoft 365 license report.
.DESCRIPTION
Read-only Microsoft Graph v1.0, public cloud. Connect first using
Microsoft.Graph.Authentication with User.Read.All and LicenseAssignment.Read.All.
For delegated use, verify Entra read roles (see README). No connection changes.
.PARAMETER OutputDirectory
Existing private directory. Each execution creates a unique subdirectory.
.PARAMETER TenantId
Expected tenant GUID. A mismatch stops the run before data collection.
.PARAMETER ResolveGroups
Resolve group names once per ID. Also grant GroupMember.Read.All.
.PARAMETER IncludeLicenseDetails
Delegated sessions only. Read licenseDetails for each licensed user.
.PARAMETER PreviewRows
Maximum rows per HTML table. CSV exports are not capped.
.PARAMETER CapacityThreshold
Percentage of enabled user seats used at which to flag a SKU.
.EXAMPLE
.\Export-M365LicenseReport.ps1 -OutputDirectory C:\Audit -TenantId $tenantId
.EXAMPLE
.\Export-M365LicenseReport.ps1 -OutputDirectory C:\Audit -TenantId $tenantId -IncludeLicenseDetails -ResolveGroups
.NOTES
An incomplete run writes a report marked PARTIEL and then throws.
The script never changes licenses. A review item is not a removal recommendation.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$OutputDirectory,
    [Parameter(Mandatory)][guid]$TenantId,
    [switch]$ResolveGroups,
    [switch]$IncludeLicenseDetails,
    [ValidateRange(1,10000)][int]$PreviewRows=1000,
    [ValidateRange(1,100)][int]$CapacityThreshold=90
)
$ErrorActionPreference='Stop'
$context=Get-MgContext
if (!$context -or $TenantId -eq [guid]::Empty -or $context.TenantId -ne $TenantId.ToString() -or
    $context.Environment -ne 'Global' -or $context.AuthType -notin 'Delegated','AppOnly') {
    throw 'Check the tenant, public cloud and Graph connection.'
}
if ($IncludeLicenseDetails -and $context.AuthType -ne 'Delegated') {
    throw 'licenseDetails requires a delegated connection. Omit -IncludeLicenseDetails for app-only.'
}
$root=Get-Item -LiteralPath $OutputDirectory
if ($root -isnot [IO.DirectoryInfo]) { throw 'Expected an existing private directory.' }
$started=[datetime]::UtcNow
$folder=Join-Path $root.FullName ('M365-'+$started.ToString('yyyyMMdd-HHmmss')+'-'+[guid]::NewGuid().ToString('N'))
$template=Get-Content -LiteralPath (Join-Path $PSScriptRoot 'Report.html') -Raw
[void][IO.Directory]::CreateDirectory($folder)
$schemas=[ordered]@{
    '01-TenantLicenses'='SkuId;Sku;AppliesTo;Status;Enabled;Warning;Suspended;LockedOut;Assigned;Balance;UsedPercent'
    '02-Users'='UserId;UPN;DisplayName;UserType;AccountEnabled;UsageLocation;LicenseCount;Products;Details'
    '03-UserLicenses'='UserId;UPN;SkuId;Sku;SourceCount;Origin;DisabledPlanIds'
    '04-LicenseAssignments'='UserId;UPN;SkuId;Sku;Origin;GroupId;GroupName;State;Error;DisabledPlanIds;Updated'
    '05-ServicePlans'='UserId;UPN;SkuId;Sku;PlanId;Plan;DisabledInAssignedLicense;ProvisioningStatus'
    '06-AssignmentErrors'='UserId;UPN;SkuId;Sku;Origin;GroupId;State;Error'
    '07-Review'='Reason;UserId;UPN;SkuId;Sku;Detail'
    '08-CollectionErrors'='Stage;ObjectId;Reason'
}
$tables=[ordered]@{}
$writers=@{}
$counts=@{Licensed=0;Unlicensed=0;Unknown=0;DisabledLicensed=0;UsersComplete=$false;SkusComplete=$false}
$groups=@{}
$catalog=@{}
$seen=@{}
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
function Get-GroupLabel([string]$Id) {
    if (!$ResolveGroups -or !$Id) { return '' }
    if (!$groups.ContainsKey($Id)) {
        try {
            $gid=[guid]$Id
            $group=Get-GraphData "$graph/groups/${gid}?`$select=id,displayName"
            if (!$group.displayName -or $group.id -ne $Id) { throw 'Missing group.' }
            $groups[$Id]=$group.displayName
        } catch { $groups[$Id]=''; Add-Issue Groups $Id 'Name unavailable' }
    }
    $groups[$Id]
}
function Get-SkuLabel([string]$Id) {
    if ($catalog.ContainsKey($Id)) { return $catalog[$Id].skuPartNumber }
    'Unknown'
}
function Write-UserData($Account) {
    $uid=[string]$Account.id
    $upn=[string]$Account.userPrincipalName
    if (!$uid -or $seen.ContainsKey($uid)) { Add-Issue Users $uid 'Missing or repeated user ID'; return }
    $seen[$uid]=$true
    $licenses=@{}
    $states=@{}
    $detailIndex=@{}
    $detailStatus='NotRequested'
    $known=$null -ne $Account.assignedLicenses
    if (!$known) { Add-Issue Users $uid 'assignedLicenses unavailable' }
    if ($null -eq $Account.licenseAssignmentStates) { Add-Issue Users $uid 'licenseAssignmentStates unavailable' }
    if ($null -eq $Account.accountEnabled) { Add-Issue Users $uid 'accountEnabled unavailable' }
    foreach ($assignment in $Account.licenseAssignmentStates) {
        $sku=[string]$assignment.skuId
        $label=Get-SkuLabel $sku
        $groupId=[string]$assignment.assignedByGroup
        $origin=if ($groupId) { 'Group' } elseif ($assignment.Contains('assignedByGroup')) { 'Direct' } else { 'Unknown' }
        if ($null -eq $assignment.disabledPlans) { Add-Issue Assignments $uid 'Disabled plans unavailable' }
        if ($origin -eq 'Unknown' -or !$sku -or !$assignment.state) { Add-Issue Assignments $uid 'Incomplete assignment' }
        if (!$states.ContainsKey($sku)) { $states[$sku]=[Collections.Generic.List[string]]::new() }
        $states[$sku].Add($origin)
        $name=Get-GroupLabel $groupId
        Write-Row 4 @($uid,$upn,$sku,$label,$origin,$groupId,$name,$assignment.state,$assignment.error,($assignment.disabledPlans -join ','),$assignment.lastUpdatedDateTime)
        if ($assignment.state -in 'Error','ActiveWithError' -or ($assignment.error -and $assignment.error -ne 'None')) {
            Write-Row 6 @($uid,$upn,$sku,$label,$origin,$groupId,$assignment.state,$assignment.error)
        }
    }
    foreach ($lic in $Account.assignedLicenses) {
        $sku=[string]$lic.skuId
        if (!$sku) { Add-Issue Licenses $uid 'Missing SKU'; $known=$false; continue }
        if ($licenses.ContainsKey($sku)) { Add-Issue Licenses $uid 'Duplicate assigned SKU'; continue }
        $licenses[$sku]=$lic
    }
    if ($IncludeLicenseDetails -and $licenses.Count) {
        try {
            $userGuid=[guid]$uid
            $details=@(Get-GraphList "$graph/users/$userGuid/licenseDetails")
            foreach ($detail in $details) {
                foreach ($plan in $detail.servicePlans) {
                    $detailIndex["$($detail.skuId)|$($plan.servicePlanId)"]=$plan.provisioningStatus
                }
            }
            $detailStatus='Read'
        } catch { $detailStatus='Unavailable'; Add-Issue Details $uid 'licenseDetails request failed' }
    } elseif (!$licenses.Count -and $known) { $detailStatus='NotApplicable' }
    $products=[Collections.Generic.List[string]]::new()
    foreach ($sku in ($licenses.Keys | Sort-Object)) {
        $label=Get-SkuLabel $sku
        $products.Add($label)
        $sources=$states[$sku]
        $origin='Unknown'
        if ($sources.Count) {
            $origin=($sources | Sort-Object -Unique) -join '+'
            if ($sources.Count -gt 1) { Write-Row 7 @('MultipleSources',$uid,$upn,$sku,$label,$origin) }
        } else { Write-Row 7 @('NoAssignmentState',$uid,$upn,$sku,$label,'Check source') }
        $disabled=$licenses[$sku].disabledPlans
        if ($null -eq $disabled) { Add-Issue Licenses $uid "Disabled plans unavailable for $sku" }
        Write-Row 3 @($uid,$upn,$sku,$label,$sources.Count,$origin,($disabled -join ','))
        if (!$catalog.ContainsKey($sku)) { Add-Issue Catalog $uid "Unknown SKU $sku"; continue }
        $missing=$false
        foreach ($plan in $catalog[$sku].servicePlans) {
            if ($plan.appliesTo -ne 'User') { continue }
            $pidValue=$plan.servicePlanId
            $off=if ($null -eq $disabled) { 'Unknown' } else { $disabled -contains $pidValue }
            $status='NotCollected'
            if ($IncludeLicenseDetails) {
                $status=$detailIndex["$sku|$pidValue"]
                if (!$status) { $status='Unknown'; $missing=$true }
                if ($status -eq 'Error') { Write-Row 7 @('PlanError',$uid,$upn,$sku,$label,$plan.servicePlanName) }
            }
            Write-Row 5 @($uid,$upn,$sku,$label,$pidValue,$plan.servicePlanName,$off,$status)
        }
        if ($missing -and $detailStatus -ne 'Unavailable') {
            $detailStatus='Partial'; Add-Issue Details $uid "Missing plan status for $sku"
        }
    }
    $number=$licenses.Count
    if (!$known) { $counts.Unknown++; $number='Unknown' }
    elseif (!$number) { $counts.Unlicensed++ }
    else {
        $counts.Licensed++
        if ($Account.accountEnabled -is [bool] -and !$Account.accountEnabled) {
            $counts.DisabledLicensed++
            Write-Row 7 @('DisabledLicensed',$uid,$upn,'','',($products -join ','))
        }
    }
    Write-Row 2 @($uid,$upn,$Account.displayName,$Account.userType,$Account.accountEnabled,$Account.usageLocation,$number,($products -join ','),$detailStatus)
}

try {
    $n=0
    foreach ($key in $schemas.Keys) {
        $n++
        $tables["$n"]=@{Columns=$schemas[$key].Split(';');Rows=[Collections.Generic.List[object]]::new();Count=0}
        $writers[$n]=[IO.StreamWriter]::new((Join-Path $folder "$key.csv"),$false,[Text.UTF8Encoding]::new($true))
        $writers[$n].WriteLine($schemas[$key])
    }
    try {
        $skus=@(Get-GraphList "$graph/subscribedSkus")
        $counts.SkusComplete=$true
    } catch { $skus=@(); Add-Issue Catalog $TenantId 'subscribedSkus request failed' }
    foreach ($item in $skus) {
        $sku=[string]$item.skuId
        if (!$sku -or $catalog.ContainsKey($sku)) { Add-Issue Catalog $sku 'Missing or duplicate SKU'; continue }
        $catalog[$sku]=$item
        $enabled=$item.prepaidUnits.enabled
        $used=$item.consumedUnits
        $balance=$null
        $rate=$null
        if ($null -eq $item.servicePlans -or $null -eq $enabled -or $null -eq $used) { Add-Issue Catalog $sku 'Incomplete SKU' }
        if ($item.appliesTo -eq 'User' -and $null -ne $enabled -and $null -ne $used) {
            $balance=[long]$enabled-[long]$used
            if ($enabled -gt 0) { $rate=[math]::Round(100.0*$used/$enabled,2) }
            if ($balance -lt 0 -or ($enabled -gt 0 -and 100.0*$used/$enabled -ge $CapacityThreshold)) {
                Write-Row 7 @('Capacity','','',$sku,$item.skuPartNumber,"$used / $enabled")
            }
        }
        if ($item.capabilityStatus -ne 'Enabled') { Write-Row 7 @('SkuStatus','','',$sku,$item.skuPartNumber,$item.capabilityStatus) }
        Write-Row 1 @($sku,$item.skuPartNumber,$item.appliesTo,$item.capabilityStatus,$enabled,$item.prepaidUnits.warning,$item.prepaidUnits.suspended,$item.prepaidUnits.lockedOut,$used,$balance,$rate)
    }
    $select='id,userPrincipalName,displayName,userType,accountEnabled,usageLocation,assignedLicenses,licenseAssignmentStates'
    $uri="$graph/users?`$select=$select&`$top=100"
    $pages=[Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    while ($uri) {
        try {
            if (!$pages.Add($uri)) { throw 'Repeated user page.' }
            $page=Get-GraphData $uri
            if ($null -eq $page.value) { throw 'Missing users.' }
        } catch { Add-Issue Users $TenantId 'User pagination incomplete'; break }
        foreach ($account in $page.value) { Write-UserData $account }
        $uri=[string]$page.'@odata.nextLink'
        if (!$uri) { $counts.UsersComplete=$true }
    }
} finally { foreach ($writer in $writers.Values) { $writer.Dispose() } }
$payload=@{Tenant=$TenantId.ToString();UTC=$started.ToString('u');Mode=[string]$context.AuthType
    Details=[bool]$IncludeLicenseDetails;Groups=[bool]$ResolveGroups;Counts=$counts;Tables=$tables;Threshold=$CapacityThreshold}
$json=ConvertTo-Json -InputObject $payload -Depth 9 -Compress -EscapeHandling EscapeHtml
$html=$template.Replace('<!--DATA-->',$json)
$path=Join-Path $folder 'M365-LicenseReport.html'
[IO.File]::WriteAllText($path,$html,[Text.UTF8Encoding]::new($false))
[pscustomobject]@{Report=$path;Users=$tables['2'].Count;AssignmentErrors=$tables['6'].Count;CollectionErrors=$tables['8'].Count}
if ($tables['8'].Count) { throw "Incomplete collection. See 08-CollectionErrors.csv in $folder" }

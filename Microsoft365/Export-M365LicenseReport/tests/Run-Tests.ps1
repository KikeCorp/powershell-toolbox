#requires -Version 5.1
# Offline only. Run in a fresh process. No credentials or real Graph calls.
[CmdletBinding()]
param([string]$KeepSample)
$ErrorActionPreference='Stop'
$tool=Join-Path (Split-Path $PSScriptRoot) 'Export-M365LicenseReport.ps1'
$tenant=[guid]::NewGuid().ToString()
$u1=[guid]::NewGuid().ToString()
$u2=[guid]::NewGuid().ToString()
$g1=[guid]::NewGuid().ToString()
$g2=[guid]::NewGuid().ToString()
$sku1='05e9a617-0261-4cee-bb44-138d3ef5d965'
$sku2=[guid]::NewGuid().ToString()
$plan1=[guid]::NewGuid().ToString()
$plan2=[guid]::NewGuid().ToString()
$test=@{Mode='Delegated';Groups=0;Details=0;Fail='';Calls=0;Passed=0;Sleep=0}
function Get-MgContext { @{TenantId=$tenant;AuthType=$test.Mode;Environment='Global'} }
function Start-Sleep { param($Seconds) $test.Sleep++ }
function Invoke-MgGraphRequest {
    param($Method,$Uri,$OutputType)
    if ($Method -ne 'GET' -or $OutputType -ne 'Hashtable') { throw 'Unexpected operation' }
    $test.Calls++
    if ($Uri -like '*/subscribedSkus') {
        if ($test.Fail -eq 'Retry' -and !$test.Sleep) {
            $ex=[Exception]::new('throttled')
            Add-Member -InputObject $ex -NotePropertyName StatusCode -NotePropertyValue 429
            throw $ex
        }
        return @{value=@(
            @{skuId=$sku1;skuPartNumber='SPE_E3';appliesTo='User';prepaidUnits=@{enabled=$(if ($test.Single) {1} else {10});warning=1;suspended=2;lockedOut=0};consumedUnits=$(if ($test.Single) {1} else {9});capabilityStatus='Enabled';servicePlans=@(
                @{servicePlanId=$plan1;servicePlanName='EXCHANGE_S_ENTERPRISE';appliesTo='User'}
                @{servicePlanId=$plan2;servicePlanName='TEAMS1';appliesTo='User'}
                @{servicePlanId='org';servicePlanName='CompanyPlan';appliesTo='Company'}
            )}
            @{skuId=$sku2;skuPartNumber='TEST';appliesTo='User';prepaidUnits=@{enabled=0};consumedUnits=1;capabilityStatus='Suspended';servicePlans=@()}
        )}
    }
    if ($Uri -like '*/groups/*') {
        $test.Groups++
        if ($test.Fail -eq 'Groups') { throw 'denied' }
        $key=($Uri.Split('?')[0]).Split('/')[-1]
        return @{id=$key;displayName='M365-'+$key.Substring(0,4)}
    }
    if ($Uri -like '*/licenseDetails') {
        $test.Details++
        if ($test.Fail -eq 'Details') { throw 'denied' }
        return @{value=@(@{skuId=$sku1;servicePlans=@(@{servicePlanId=$plan1;provisioningStatus='Success'},@{servicePlanId=$plan2;provisioningStatus='Disabled'})})}
    }
    if ($Uri -eq 'https://graph.microsoft.com/v1.0/users?next=2') {
        if ($test.Fail -eq 'Page') { throw 'denied' }
        $second=@{id=$u2;userPrincipalName='guest@example.org';displayName='=SUM(1+2)';accountEnabled=$true;userType='Guest'
            assignedLicenses=@();licenseAssignmentStates=@(@{skuId=$sku2;assignedByGroup=$g1;state='Error';error='CountViolation';disabledPlans=@()})}
        if ($test.Fail -eq 'Missing') { $second.Remove('assignedLicenses') }
        return @{value=@($second)}
    }
    if ($Uri.Contains('/users?$select=') -and $Uri.Contains('licenseAssignmentStates')) {
        $first=@{id=$u1;userPrincipalName='alice@example.org';displayName='Alice </script><b>test</b>';accountEnabled=$false;userType='Member';usageLocation='FR'
            assignedLicenses=@(@{skuId=$sku1;disabledPlans=@($plan2)})
            licenseAssignmentStates=@(
                @{skuId=$sku1;assignedByGroup=$null;lastUpdatedDateTime='2025-11-13T10:07:23.0766822+01:00';state='Active';disabledPlans=@($plan2)}
                @{skuId=$sku1;assignedByGroup=$g1;state='Active';disabledPlans=@()}
                @{skuId=$sku1;assignedByGroup=$g2;state='ActiveWithError';error='DependencyViolation';disabledPlans=@($plan2)}
            )}
        $link=if ($test.Fail -eq 'Host') { 'https://invalid.example/users' } else { 'https://graph.microsoft.com/v1.0/users?next=2' }
        return @{value=@($first);'@odata.nextLink'=$link}
    }
    throw "Unexpected URI $Uri"
}
function Assert-True($Condition,$Label) {
    if (!$Condition) { throw "FAILED $Label" }
    $test.Passed++
    Write-Host "PASS $Label"
}
function Read-Table([int]$Number) {
    $file=Get-ChildItem -LiteralPath (Split-Path $result.Report) -Filter "0$Number-*.csv"
    Import-Csv -LiteralPath $file.FullName -Delimiter ';'
}
$temp=[IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString('N'))))
$params=@{OutputDirectory=$temp.FullName;TenantId=$tenant}
try {
    $helpInfo=Get-Help -Name $tool -Full -ErrorAction Stop
    Assert-True ($helpInfo.Synopsis -like '*Microsoft 365*' -and
        @($helpInfo.parameters.parameter).Count -eq 6 -and
        @($helpInfo.examples.example).Count -eq 2) 'comment-based help is discoverable'
    $result=& $tool @params -ResolveGroups -IncludeLicenseDetails
    Assert-True ($result.Users -eq 2) 'two user pages'
    Assert-True ($result.AssignmentErrors -eq 2 -and !$result.CollectionErrors) 'separate error types'
    Assert-True ($test.Groups -eq 2) 'one lookup per group'
    Assert-True ($test.Details -eq 1) 'details only for licensed users'
    $products=@(Read-Table 1)
    Assert-True ($products[0].Balance -eq '1' -and $products[0].UsedPercent -eq '90') 'enabled seats only'
    Assert-True ($products[1].Balance -eq '-1' -and !$products[1].UsedPercent) 'zero denominator and negative balance'
    Assert-True ($products[0].ProductName -eq 'Microsoft 365 E3' -and $products[0].OfferType -eq 'Commercial') 'product reference'
    Assert-True ($products[1].OfferType -eq 'Unknown' -and $products[1].ProductName -eq 'TEST') 'unknown fallback'
    Assert-True ($products[0].UserPlans -eq '2' -and $products[0].DisabledPlans -eq '1' -and $products[0].Success -eq '1') 'per product totals'
    Assert-True (@(Read-Table 4)[0].Updated -ceq '2025-11-13T09:07:23.0766822Z') 'ISO UTC offset'
    $users=@(Read-Table 2)
    Assert-True ($users[1].DisplayName.StartsWith("'=")) 'spreadsheet protection'
    Assert-True ($users[1].LicenseCount -eq '0' -and $users[1].UserType -eq 'Guest') 'unlicensed guest'
    $licenses=@(Read-Table 3)
    Assert-True ($licenses.Count -eq 1 -and $licenses[0].SourceCount -eq '3') 'one product with three sources'
    Assert-True ($licenses[0].Origin -eq 'Direct+Group') 'mixed assignment'
    Assert-True (@(Read-Table 4).Count -eq 4) 'failed assignment without effective product retained'
    $plans=@(Read-Table 5)
    Assert-True ($plans.Count -eq 2 -and $plans[1].DisabledInAssignedLicense -eq 'True') 'user plans only'
    Assert-True ($plans[0].ProvisioningStatus -eq 'Success') 'delegated status'
    Assert-True (@(Read-Table 6)[1].Error -eq 'CountViolation') 'failed group assignment'
    $review=@(Read-Table 7)
    foreach ($reason in 'Capacity','DisabledLicensed','MultipleSources','SkuStatus','SuspendedUnits','OverCapacity') {
        Assert-True ($review.Reason -contains $reason) $reason
    }
    Assert-True (@(Read-Table 8).Count -eq 0) 'empty file has header only'
    $html=Get-Content $result.Report -Raw -Encoding UTF8
    Assert-True (!$html.Contains('Alice </script>')) 'HTML data escaped'
    if ($KeepSample) { Copy-Item -LiteralPath $result.Report -Destination $KeepSample -ErrorAction Stop }
    $oldSku=$sku1
    $sku1='a403ebcc-fae0-4ca2-8c8c-7a907fd6c235'
    $result=& $tool @params
    Assert-True (@(Read-Table 7).Reason -contains 'FreeCapacityInfo') 'free information'
    $sku1=$oldSku
    $test.Single=$true
    $result=& $tool @params
    Assert-True (@(Read-Table 7).Reason -contains 'SingleSeatInfo') 'single seat information'
    $test.Single=$false
    $test.Mode='AppOnly'
    $result=& $tool @params -PreviewRows 1
    Assert-True ($test.Details -eq 1 -and $test.Groups -eq 2) 'no optional reads by default'
    Assert-True (@(Read-Table 5)[0].ProvisioningStatus -eq 'NotCollected') 'not collected is not disabled'
    Assert-True (@(Read-Table 4).Count -eq 4) 'preview limit does not cap CSV'
    $before=$test.Calls
    $blocked=$false
    try { & $tool @params -IncludeLicenseDetails } catch { $blocked=$true }
    Assert-True ($blocked -and $test.Calls -eq $before) 'app-only detail rejected'
    $blocked=$false
    try { & $tool -TenantId ([guid]::NewGuid()) -OutputDirectory $temp.FullName } catch { $blocked=$true }
    Assert-True ($blocked -and $test.Calls -eq $before) 'wrong tenant rejected'
    $test.Mode='Delegated'
    $test.Fail='Retry'
    $result=& $tool @params
    Assert-True ($test.Sleep -eq 1) '429 bounded retry'
    foreach ($case in 'Groups','Details','Page','Missing','Host') {
        $test.Fail=$case
        $captured=[Collections.Generic.List[object]]::new()
        $errorSeen=$false
        try { & $tool @params -ResolveGroups -IncludeLicenseDetails | ForEach-Object { $captured.Add($_) } }
        catch { $errorSeen=$_.Exception.Message -like 'Incomplete collection*' }
        $result=$captured[0]
        Assert-True ($errorSeen -and $result.CollectionErrors -gt 0 -and @(Read-Table 8).Count -gt 0) "partial report $case"
        if ($case -eq 'Missing') { Assert-True (@(Read-Table 2)[1].LicenseCount -eq 'Unknown') 'missing data is not zero' }
    }
    Write-Host "$($test.Passed) checks passed"
} finally { $temp.Delete($true) }

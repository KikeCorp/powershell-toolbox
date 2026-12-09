#Requires -Version 5.1
<#
.SYNOPSIS
    Exports Microsoft Entra ID organizational branding and related licensing information.
.DESCRIPTION
    Collects default and language-specific company branding using Microsoft Graph v1.0.
    Exports configuration, configured image streams, legacy CSS, license inventory,
    service plans, SHA256 hashes, operation logs and a standalone HTML assessment.
    All Microsoft Graph requests are GET requests. No tenant settings are changed.
    The export is an audit snapshot, not an automated restoration package.
.PARAMETER OutputPath
    Parent directory for a new timestamped export folder.
.PARAMETER TenantId
    Optional expected tenant GUID. A mismatched existing connection is rejected.
.PARAMETER CurrentSession
    Requires an existing Microsoft Graph connection instead of signing in.
.PARAMETER OpenReport
    Opens the generated HTML report after the export.
.EXAMPLE
    .\Export-EntraCompanyBranding.ps1 -CurrentSession -OutputPath .\Exports -OpenReport
.EXAMPLE
    .\Export-EntraCompanyBranding.ps1 -TenantId '00000000-0000-0000-0000-000000000000'
.NOTES
    Version: 1.0.1
    Author: KikeCorp
    Requires Microsoft.Graph.Authentication (SDK 2.x or later).
    Uses Organization.Read.All for branding and licensing. A supported Entra role
    and consent are required. No permissions with write access are requested.
    Exports may contain tenant identifiers, public branding and license inventory.
.LINK
    https://learn.microsoft.com/graph/api/organizationalbranding-get?view=graph-rest-1.0
#>
[CmdletBinding()]
param(
    [string]$OutputPath = (Join-Path (Get-Location).Path 'EntraBranding-Exports'),
    [guid]$TenantId,
    [switch]$CurrentSession,
    [switch]$OpenReport
)
$ErrorActionPreference = 'Stop'
$version = '1.0.1'
if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication | Where-Object Version -ge ([version]'2.0'))) {
    throw 'Install-Module Microsoft.Graph.Authentication -Scope CurrentUser -Force'
}
Import-Module Microsoft.Graph.Authentication -MinimumVersion 2.0
$ctx = Get-MgContext
if (-not $ctx) {
    if ($CurrentSession) { throw 'No existing Microsoft Graph connection.' }
    $connect = @{ Scopes = 'Organization.Read.All'; ContextScope = 'Process'; NoWelcome = $true }
    if ($PSBoundParameters.ContainsKey('TenantId')) { $connect.TenantId = $TenantId.ToString() }
    Connect-MgGraph @connect
    $ctx = Get-MgContext
}
if (-not $ctx -or -not $ctx.TenantId) { throw 'Microsoft Graph connection unavailable.' }
if ($PSBoundParameters.ContainsKey('TenantId') -and ([guid]$ctx.TenantId -ne $TenantId)) {
    throw 'Connected tenant differs from the requested tenant. Disconnect-MgGraph and reconnect explicitly.'
}
if ($ctx.Environment -ne 'Global') { throw 'This version supports the Global Microsoft Graph cloud only.' }
if ($ctx.AuthType -ne 'Delegated') { throw 'This version requires delegated authentication.' }
if ($ctx.Scopes -notcontains 'Organization.Read.All') {
    throw 'Reconnect using Connect-MgGraph -Scopes Organization.Read.All -ContextScope Process.'
}
$orgId = ([guid]$ctx.TenantId).ToString()
$base = 'https://graph.microsoft.com/v1.0'
$brandingUri = "$base/organization/$orgId/branding"
$root = Join-Path $OutputPath ('EntraBranding-{0}-{1}' -f (Get-Date -Format 'yyyyMMdd-HHmmss'), ([guid]::NewGuid().ToString('N').Substring(0,8)))
$root = (New-Item -ItemType Directory -Path $root -Force).FullName
$logs = New-Object 'System.Collections.Generic.List[object]'
$assets = New-Object 'System.Collections.Generic.List[object]'
$profiles = New-Object 'System.Collections.Generic.List[object]'
$utf8 = [System.Text.UTF8Encoding]::new($false)

function Write-Log {
    param([string]$Status,[string]$Operation,[string]$Message)
    $logs.Add([pscustomobject]@{ Time=(Get-Date).ToString('o'); Status=$Status; Operation=$Operation; Message=$Message })
    Write-Host "[$Status] $Operation - $Message"
}
function Save-Json {
    param([string]$Path,[AllowNull()][object]$Data)
    [IO.File]::WriteAllText($Path, (ConvertTo-Json -InputObject $Data -Depth 50), $utf8)
}
function Save-Csv {
    param([string]$Path,[object[]]$Rows,[string[]]$Columns)
    if ($Rows.Count -gt 0) { $Rows | Select-Object $Columns | Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding UTF8 }
    else { [IO.File]::WriteAllText($Path, (($Columns | ForEach-Object { '"' + $_ + '"' }) -join ',') + [Environment]::NewLine, $utf8) }
}
function Get-StatusCode {
    param($Record)
    foreach ($candidate in @($Record.Exception.Response.StatusCode, $Record.Exception.StatusCode)) {
        if ($null -ne $candidate) { try { return [int]$candidate } catch {} }
    }
    if ($Record.Exception.Message -match '(?i)\b(400|401|403|404|429|500|502|503|504)\b') { return [int]$Matches[1] }
    return 0
}
function Get-GraphCollection {
    param([string]$Uri)
    $visited = @{}
    $items = New-Object 'System.Collections.Generic.List[object]'
    while ($Uri) {
        $parsed = [uri]$Uri
        if ($parsed.Scheme -ne 'https' -or $parsed.Host -ne 'graph.microsoft.com' -or $parsed.Port -ne 443 -or $parsed.UserInfo -or -not $parsed.AbsolutePath.StartsWith('/v1.0/')) { throw 'Unexpected Graph pagination URL.' }
        if ($visited.ContainsKey($Uri)) { throw 'Repeated Graph pagination URL.' }
        $visited[$Uri] = $true
        $page = Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType Hashtable -ErrorAction Stop
        if ($null -eq $page -or -not $page.Contains('value')) { throw 'Graph collection response has no value property.' }
        foreach ($item in $page.value) { $items.Add($item) }
        $Uri = $page['@odata.nextLink']
    }
    $items.ToArray()
}
function Get-ImageExtension {
    param([byte[]]$Bytes)
    if ($Bytes.Length -ge 8 -and [BitConverter]::ToString($Bytes,0,8) -eq '89-50-4E-47-0D-0A-1A-0A') { return 'png' }
    if ($Bytes.Length -ge 3 -and [BitConverter]::ToString($Bytes,0,3) -eq 'FF-D8-FF') { return 'jpg' }
    if ($Bytes.Length -ge 4 -and [BitConverter]::ToString($Bytes,0,4) -eq '00-00-01-00') { return 'ico' }
    return $null
}
function Export-Assets {
    param([string]$Locale,[System.Collections.IDictionary]$Config,[string]$Folder)
    $localeUri = if ($Locale -eq 'default') { 'default' } else { [uri]::EscapeDataString($Locale) }
    foreach ($name in @('backgroundImage','bannerLogo','headerLogo','squareLogo','squareLogoDark','favicon','customCSS')) {
        $key = $name + 'RelativeUrl'
        $row = [ordered]@{ Locale=$Locale; Asset=$name; Status=''; File=''; Bytes=0; SHA256=''; Details='' }
        $tmp = Join-Path $Folder ($name + '.partial')
        if ($Config.Contains($key) -and [string]::IsNullOrWhiteSpace([string]$Config[$key])) {
            $row.Status = 'NotConfigured'
            $row.Details = 'No asset URL returned by Graph.'
        } else {
            try {
                Invoke-MgGraphRequest -Method GET -Uri "$brandingUri/localizations/$localeUri/$name" -OutputFilePath $tmp -ErrorAction Stop | Out-Null
                if (-not (Test-Path -LiteralPath $tmp -PathType Leaf)) { throw 'No downloaded file was returned.' }
                $bytes = [IO.File]::ReadAllBytes($tmp)
                if ($bytes.Length -eq 0) { throw 'Empty response for asset.' }
                if ($name -eq 'customCSS') {
                    $css = [Text.Encoding]::UTF8.GetString($bytes).TrimStart([char]0xFEFF).Trim()
                    if ($css -eq '{}' -or $css -eq 'null' -or $css -match '^\s*(<|\{\s*")' -or -not $css) { throw 'Unexpected or empty CSS response.' }
                    $extension = 'css'
                } else {
                    $extension = Get-ImageExtension -Bytes $bytes
                    if (-not $extension) { throw 'Response is not a recognized PNG, JPEG or ICO image.' }
                }
                $fileName = "$name.$extension"
                $destination = Join-Path $Folder $fileName
                Move-Item -LiteralPath $tmp -Destination $destination
                $row.Status = 'Exported'
                $row.File = "profiles/$Locale/$fileName"
                $row.Bytes = (Get-Item -LiteralPath $destination).Length
                $row.SHA256 = (Get-FileHash -LiteralPath $destination -Algorithm SHA256).Hash
            } catch {
                $row.Status = 'Failed'
                $row.Details = $_.Exception.Message
                Write-Log 'ERROR' "$Locale/$name" $row.Details
            } finally {
                if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force }
            }
        }
        $assets.Add([pscustomobject]$row)
        if ($row.Status -ne 'Failed') { Write-Log 'INFO' "$Locale/$name" $row.Status }
    }
}
function Export-Profile {
    param([string]$Locale,[System.Collections.IDictionary]$Config)
    $folder = (New-Item -ItemType Directory -Path (Join-Path (Join-Path $root 'profiles') $Locale) -Force).FullName
    Save-Json -Path (Join-Path $folder 'Branding.json') -Data $Config
    $profiles.Add([pscustomobject]@{ Locale=$Locale; Configuration=$Config })
    Export-Assets -Locale $Locale -Config $Config -Folder $folder
}
function ConvertTo-EntraBrandingHtmlEncodedText([object]$Value) { [Net.WebUtility]::HtmlEncode([string]$Value) }
function Table-Html {
    param([object[]]$Rows,[string[]]$Columns)
    if ($Rows.Count -eq 0) { return '<p class="muted">No rows returned. Check collection status below.</p>' }
    $head = ($Columns | ForEach-Object { '<th>' + (ConvertTo-EntraBrandingHtmlEncodedText $_) + '</th>' }) -join ''
    $body = foreach ($row in $Rows) {
        '<tr>' + (($Columns | ForEach-Object { '<td>' + (ConvertTo-EntraBrandingHtmlEncodedText $row.$_) + '</td>' }) -join '') + '</tr>'
    }
    '<div class="scroll"><table><thead><tr>' + $head + '</tr></thead><tbody>' + ($body -join '') + '</tbody></table></div>'
}
Write-Log 'INFO' 'Connection' "Tenant $orgId; delegated; Graph v1.0."
$skuRows = @(); $planRows = @(); $licenseStatus = 'Failed'; $defaultStatus = 'Failed'; $localStatus = 'Failed'
try {
    $skus = @(Get-GraphCollection -Uri "$base/subscribedSkus")
    Save-Json -Path (Join-Path $root 'SubscribedSkus.json') -Data $skus
    $skuRows = @(foreach ($sku in $skus) {
        [pscustomobject]@{ SkuPartNumber=$sku.skuPartNumber; SkuId=$sku.skuId; CapabilityStatus=$sku.capabilityStatus; Enabled=$sku.prepaidUnits.enabled; Consumed=$sku.consumedUnits }
    })
    $planRows = @(foreach ($sku in $skus) { foreach ($plan in $sku.servicePlans) {
        [pscustomobject]@{ SkuPartNumber=$sku.skuPartNumber; ServicePlanName=$plan.servicePlanName; ServicePlanId=$plan.servicePlanId; ProvisioningStatus=$plan.provisioningStatus; AppliesTo=$plan.appliesTo }
    } })
    $licenseStatus = 'Collected'
    Write-Log 'INFO' 'Licenses' "$($skuRows.Count) SKUs and $($planRows.Count) service plan rows."
} catch { Write-Log 'ERROR' 'Licenses' $_.Exception.Message }
Save-Csv -Path (Join-Path $root 'Licenses.csv') -Rows $skuRows -Columns @('SkuPartNumber','SkuId','CapabilityStatus','Enabled','Consumed')
Save-Csv -Path (Join-Path $root 'ServicePlans.csv') -Rows $planRows -Columns @('SkuPartNumber','ServicePlanName','ServicePlanId','ProvisioningStatus','AppliesTo')
$config = $null
try {
    $config = Invoke-MgGraphRequest -Method GET -Uri $brandingUri -Headers @{'Accept-Language'='0'} -SkipHeaderValidation -OutputType Hashtable -ErrorAction Stop
    if ($null -eq $config -or -not $config.id) { throw 'Default branding response has no ID.' }
    $defaultStatus = 'Retrieved'
} catch {
    if ((Get-StatusCode $_) -eq 404) { $defaultStatus = 'NotConfigured'; Write-Log 'INFO' 'Default branding' 'Graph returned 404 (no default branding).' }
    else { Write-Log 'ERROR' 'Default branding' $_.Exception.Message }
}
if ($defaultStatus -eq 'Retrieved') {
    try {
        Export-Profile -Locale 'default' -Config $config
        $defaultStatus = 'Collected'
        Write-Log 'INFO' 'Default branding' 'Configuration exported.'
    } catch { $defaultStatus = 'Failed'; Write-Log 'ERROR' 'Default branding export' $_.Exception.Message }
}
try {
    $localizations = @(Get-GraphCollection -Uri "$brandingUri/localizations")
    Save-Json -Path (Join-Path $root 'Localizations.json') -Data $localizations
    $localStatus = 'Collected'
    $seen = @{}
    foreach ($local in $localizations) {
        $id = [string]$local.id
        if ($id -in @('0','default')) { continue }
        if ($id -notmatch '^[A-Za-z0-9]+(?:-[A-Za-z0-9]+)*$' -or $seen.ContainsKey($id)) {
            $localStatus = 'Partial'; Write-Log 'ERROR' 'Localizations' "Invalid or repeated locale ID: $id"; continue
        }
        $seen[$id] = $true
        try {
            $encoded = [uri]::EscapeDataString($id)
            $detail = Invoke-MgGraphRequest -Method GET -Uri "$brandingUri/localizations/$encoded" -OutputType Hashtable -ErrorAction Stop
            if ($null -eq $detail -or [string]$detail.id -ne $id) { throw 'Localization response ID mismatch.' }
            Export-Profile -Locale $id -Config $detail
        } catch { $localStatus = 'Partial'; Write-Log 'ERROR' "Locale $id" $_.Exception.Message }
    }
    Write-Log 'INFO' 'Localizations' "$($seen.Count) non-default locale(s) discovered."
} catch { $localStatus = 'Failed'; Write-Log 'ERROR' 'Localizations' $_.Exception.Message }
$assetRows = $assets.ToArray()
Save-Csv -Path (Join-Path $root 'Assets.csv') -Rows $assetRows -Columns @('Locale','Asset','Status','File','Bytes','SHA256','Details')
$premiumRows = @($planRows | Where-Object { $_.ServicePlanName -in @('AAD_PREMIUM','AAD_PREMIUM_P2') })
$sharePointRows = @($planRows | Where-Object { $_.ServicePlanName -eq 'SHAREPOINTSTANDARD' })
$errors = @($logs.ToArray() | Where-Object Status -eq 'ERROR')
$state = if ($errors.Count -gt 0 -or $licenseStatus -ne 'Collected' -or $localStatus -ne 'Collected' -or $defaultStatus -notin @('Collected','NotConfigured')) { 'PARTIAL - REVIEW REQUIRED' } else { 'COMPLETE (Graph-visible data)' }
$summary = [ordered]@{ ScriptVersion=$version; TenantId=$orgId; ExportedAtUtc=[DateTime]::UtcNow.ToString('o'); Status=$state; LicenseStatus=$licenseStatus; DefaultBrandingStatus=$defaultStatus; LocalizationStatus=$localStatus; Profiles=$profiles.Count; AssetsExported=@($assetRows | Where-Object Status -eq 'Exported').Count; AssetsFailed=@($assetRows | Where-Object Status -eq 'Failed').Count; ErrorCount=$errors.Count; PremiumPlansDetected=$premiumRows.Count; SharePointPlan1RowsDetected=$sharePointRows.Count }
Save-Json -Path (Join-Path $root 'Summary.json') -Data $summary
Write-Log 'INFO' 'Data collection result' $state
Save-Csv -Path (Join-Path $root 'ExportLog.csv') -Rows ($logs.ToArray()) -Columns @('Time','Status','Operation','Message')
$profileHtml = foreach ($profile in $profiles) {
    $configJson = ConvertTo-Json -InputObject $profile.Configuration -Depth 50
    $c = $profile.Configuration
    $settingRows = @(
        [pscustomobject]@{ Setting='Background color'; Value=$c.backgroundColor }
        [pscustomobject]@{ Setting='Layout template'; Value=$c.loginPageLayoutConfiguration.layoutTemplateType }
        [pscustomobject]@{ Setting='Header shown'; Value=$c.loginPageLayoutConfiguration.isHeaderShown }
        [pscustomobject]@{ Setting='Footer shown'; Value=$c.loginPageLayoutConfiguration.isFooterShown }
        [pscustomobject]@{ Setting='Username hint'; Value=$c.usernameHintText }
        [pscustomobject]@{ Setting='Sign-in page text'; Value=$c.signInPageText }
        [pscustomobject]@{ Setting='Hide SSPR link'; Value=$c.loginPageTextVisibilitySettings.hideCannotAccessYourAccount }
        [pscustomobject]@{ Setting='Privacy URL'; Value=$c.customPrivacyAndCookiesUrl }
        [pscustomobject]@{ Setting='Terms of use URL'; Value=$c.customTermsOfUseUrl }
    )
    $images = foreach ($asset in @($assetRows | Where-Object { $_.Locale -eq $profile.Locale -and $_.Status -eq 'Exported' -and $_.File -match '\.(png|jpg|ico)$' })) {
        $imagePath = Join-Path $root $asset.File
        $mime = switch -Regex ($asset.File) { '\.png$' {'image/png'} '\.jpg$' {'image/jpeg'} '\.ico$' {'image/x-icon'} }
        $data64 = [Convert]::ToBase64String([IO.File]::ReadAllBytes($imagePath))
        '<figure><img alt="' + (ConvertTo-EntraBrandingHtmlEncodedText $asset.Asset) + '" src="data:' + $mime + ';base64,' + $data64 + '"><figcaption>' + (ConvertTo-EntraBrandingHtmlEncodedText $asset.Asset) + '</figcaption></figure>'
    }
    '<section><h2>Branding: ' + (ConvertTo-EntraBrandingHtmlEncodedText $profile.Locale) + '</h2>' + (Table-Html -Rows $settingRows -Columns @('Setting','Value')) + '<div class="images">' + ($images -join '') + '</div><details><summary>Graph configuration JSON</summary><pre>' + (ConvertTo-EntraBrandingHtmlEncodedText $configJson) + '</pre></details></section>'
}
$summaryRows = @(foreach ($key in $summary.Keys) { [pscustomobject]@{ Metric=$key; Value=$summary[$key] } })
$html = @"
<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>Entra Company Branding Export</title>
<style>
*{box-sizing:border-box}body{margin:0;background:#f1f5f9;color:#142638;font:15px/1.5 'Segoe UI',Arial,sans-serif}header{background:#081b2c;color:white;padding:34px max(24px,calc((100% - 1120px)/2));border-bottom:4px solid #00a9dc}header p{color:#c6d9e7}h1{font-size:30px;margin:6px 0}main{max-width:1168px;margin:auto;padding:24px}section{background:white;border:1px solid #dce5ed;border-radius:10px;padding:22px;margin-bottom:18px}h2{font-size:21px;margin:0 0 14px}table{border-collapse:collapse;width:100%;font-size:13px}th,td{text-align:left;padding:9px 10px;border-bottom:1px solid #e2e8f0;vertical-align:top;overflow-wrap:anywhere}th{background:#e8f0f7}tr:nth-child(even){background:#f8fafc}.scroll{overflow-x:auto}.muted{color:#526579}.images{display:flex;flex-wrap:wrap;gap:14px}figure{margin:0 0 14px;min-width:110px;max-width:420px;padding:12px;background:#eef3f8;border-radius:6px}img{max-width:100%;max-height:200px;object-fit:contain}figcaption{font-size:12px;color:#42566b}pre{white-space:pre-wrap;overflow-wrap:anywhere;font-size:12px;background:#f1f5f9;padding:14px}summary{cursor:pointer;font-weight:600}footer{color:#526579;padding:10px 0 25px}@media print{body{background:white}section{break-inside:avoid}header{color:black;background:white}}
</style></head><body><header><p>KIKECORP / MICROSOFT ENTRA ID</p><h1>Company Branding Export</h1><p>$(ConvertTo-EntraBrandingHtmlEncodedText $state) &nbsp; | &nbsp; $(ConvertTo-EntraBrandingHtmlEncodedText $summary.ExportedAtUtc)</p></header><main>
<section><h2>Export summary</h2>$(Table-Html -Rows $summaryRows -Columns @('Metric','Value'))<p class="muted">Scope: default and browser-language branding exposed by Microsoft Graph v1.0; this is not a validated restoration package. Data may contain tenant information. License plan counts are observations, not licensing compliance conclusions.</p></section>
<section><h2>Subscribed licenses</h2>$(Table-Html -Rows $skuRows -Columns @('SkuPartNumber','CapabilityStatus','Enabled','Consumed'))</section>
<section><h2>Entra Premium and SharePoint Plan 1 indicators</h2>$(Table-Html -Rows @($premiumRows + $sharePointRows) -Columns @('SkuPartNumber','ServicePlanName','ProvisioningStatus'))<p class="muted">No matching row does not establish entitlement or absence of all premium features. Check the full ServicePlans.csv and current Microsoft licensing terms.</p><details><summary>All service plans</summary>$(Table-Html -Rows $planRows -Columns @('SkuPartNumber','ServicePlanName','ProvisioningStatus'))</details></section>
$($profileHtml -join [Environment]::NewLine)
<section><h2>Asset inventory</h2>$(Table-Html -Rows $assetRows -Columns @('Locale','Asset','Status','File','Bytes','SHA256','Details'))</section>
<section><h2>Collection log</h2>$(Table-Html -Rows ($logs.ToArray()) -Columns @('Time','Status','Operation','Message'))</section>
<footer>Export-EntraCompanyBranding.ps1 v$(ConvertTo-EntraBrandingHtmlEncodedText $version) | Read-only Microsoft Graph requests | KikeCorp</footer></main></body></html>
"@
$report = Join-Path $root 'Report.html'
[IO.File]::WriteAllText($report,$html,$utf8)
Write-Host "Report: $report"
if ($OpenReport) { try { Invoke-Item -LiteralPath $report } catch { Write-Warning "Unable to open report: $($_.Exception.Message)" } }
if ($state -like 'PARTIAL*') { Write-Warning 'Export incomplete. Review ExportLog.csv and Assets.csv before relying on the snapshot.' }
[pscustomobject]@{ Status=$state; OutputPath=$root; Report=$report; Profiles=$summary.Profiles; AssetsExported=$summary.AssetsExported; AssetsFailed=$summary.AssetsFailed; Errors=$summary.ErrorCount }

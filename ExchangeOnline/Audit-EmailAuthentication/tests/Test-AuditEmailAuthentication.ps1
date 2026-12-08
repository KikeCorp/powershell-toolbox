#Requires -Version 5.1
# Offline regression suite. No Exchange Online login, no real DNS requests.
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$sourcePath = Join-Path $root 'Audit-EmailAuthentication.ps1'
$tokens = $null; $errors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($sourcePath, [ref]$tokens, [ref]$errors)
if ($errors.Count) { throw ($errors | Out-String) }
$fixtures = Get-Content -Raw (Join-Path $PSScriptRoot 'public-key-fixtures.json') | ConvertFrom-Json
# Load function definitions only; no main script or network calls.
$functions = $ast.FindAll({param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst]}, $false)
foreach ($fn in $functions) { . ([scriptblock]::Create($fn.Extent.Text)) }
$passed = 0
function Assert-Equal($Actual,$Expected,[string]$Label) {
    if ($Actual -ne $Expected) { throw "$Label : expected [$Expected], got [$Actual]" }
    $script:passed++; Write-Host "PASS $Label"
}
foreach ($bits in @(1024,2048)) {
    foreach ($format in @('spki','pkcs1')) {
        $fixture = $fixtures.("$format$bits")
        $parsed = Get-RsaPublicKeySize $fixture
        Assert-Equal $parsed.State 'RSA_PARSED' "$format $bits structure"
        Assert-Equal $parsed.Bits $bits "$format $bits modulus"
    }
}
Assert-Equal (Get-RsaPublicKeySize 'AAAA').State 'KEY_PARSE_REVIEW' 'invalid DER'
Assert-Equal (Get-RsaPublicKeySize 'not base64').State 'KEY_PARSE_REVIEW' 'invalid Base64'
$truncated = [Convert]::ToBase64String(([Convert]::FromBase64String($fixtures.spki2048))[0..40])
Assert-Equal (Get-RsaPublicKeySize $truncated).State 'KEY_PARSE_REVIEW' 'truncated DER'
$now = [datetime]::SpecifyKind([datetime]'2026-12-08T16:00:00',[DateTimeKind]::Utc)
$config = [pscustomobject]@{
    Name='example.com'; Enabled=$true; Status='Valid'; Selector1KeySize=1024; Selector2KeySize=1024
    KeyCreationTime='2019-08-23T20:26:03Z'; RotateOnDate='2019-08-27T20:26:03Z'
    SelectorBeforeRotateOnDate='selector1'; SelectorAfterRotateOnDate='selector2'
    Selector1CNAME='selector1.example.invalid'; Selector2CNAME='selector2.example.invalid'
}
$old = Get-DkimLifecycle $config $now
Assert-Equal $old.Active 'selector2' 'historical active selector'
Assert-Equal $old.Rotation 'NO_PENDING_ROTATION' 'historical rotation'
$published1024 = [pscustomobject]@{State='PUBLISHED';KeyState='RSA_PARSED';Bits=1024}
$published2048 = [pscustomobject]@{State='PUBLISHED';KeyState='RSA_PARSED';Bits=2048}
$absent = [pscustomobject]@{State='KEY_REVIEW';KeyState='ABSENT';Bits=$null}
$errorDns = [pscustomobject]@{State='DNS_ERROR';KeyState='ERROR';Bits=$null}
Assert-Equal (Get-DkimAssessment $old $absent $published1024 $false $true) 'INACTIVE_KEY_MISSING' 'inactive absent'
Assert-Equal (Get-DkimAssessment $old $published1024 $absent $false $true) 'ACTIVE_KEY_MISSING' 'active absent'
Assert-Equal (Get-DkimAssessment $old $published1024 $errorDns $false $true) 'ACTIVE_DNS_ERROR' 'active DNS error'
Assert-Equal (Get-DkimAssessment $old $published1024 $published2048 $false $true) 'KEY_SIZE_MISMATCH' 'observed size mismatch'
Assert-Equal (Get-DkimAssessment $old $absent $published1024 $true $true) 'MANAGED_DOMAIN_REVIEW' 'managed domain'
$config.Selector1KeySize=2048; $config.KeyCreationTime='2026-12-08T15:22:45Z'; $config.RotateOnDate='2026-12-12T15:22:45Z'
$config.SelectorBeforeRotateOnDate='selector2'; $config.SelectorAfterRotateOnDate='selector1'
$pending = Get-DkimLifecycle $config $now
Assert-Equal $pending.Active 'selector2' 'pending active selector'
Assert-Equal $pending.Rotation 'PENDING' 'pending rotation'
Assert-Equal (Get-DkimAssessment $pending $published2048 $published1024 $false $true) 'ROTATION_PENDING' 'new key published'
Assert-Equal (Get-DkimAssessment $pending $absent $published1024 $false $true) 'PENDING_KEY_MISSING' 'new key absent'
$after = Get-DkimLifecycle $config ([datetime]'2026-12-13T16:00:00Z').ToUniversalTime()
Assert-Equal $after.Active 'selector1' 'after switch'
Assert-Equal $after.ActiveBits 2048 'after switch key size'
$config.Selector2KeySize=2048
$ready = Get-DkimLifecycle $config ([datetime]'2026-12-13T16:00:00Z').ToUniversalTime()
Assert-Equal (Get-DkimAssessment $ready $published2048 $published2048 $false $true) 'KEYS_2048_READY' 'both keys modern'
$config.RotateOnDate=''; $unknown = Get-DkimLifecycle $config $now
Assert-Equal $unknown.Rotation 'UNKNOWN' 'missing rotation metadata'
Assert-Equal (Get-DkimAssessment $unknown $published2048 $published2048 $false $true) 'ACTIVE_SELECTOR_UNKNOWN' 'unknown active selector'
Assert-Equal (Get-DkimLifecycle $null $now).Rotation 'NOT_CONFIGURED' 'no config'
Assert-Equal (Format-Utc (Convert-ExoDateUtc '2026-12-12T16:22:45+01:00')) '2026-12-12 15:22:45Z' 'explicit offset conversion'
Assert-Equal (Convert-ExoDateUtc '12/12/2026 15:22:45') $null 'ambiguous localized string'
# End-to-end smoke test with mock Exchange and DNS. Scriptblock creation strips
# only #Requires directives so the test does not require the Exchange module.
function Get-AcceptedDomain { [pscustomobject]@{DomainName='example.com';DomainType='Authoritative'} }
function Get-DkimSigningConfig {
    [pscustomobject]@{Name='example.com';Enabled=$true;Status='Valid';Selector1KeySize=2048;Selector2KeySize=2048;Selector1CNAME='selector1.example.invalid';Selector2CNAME='selector2.example.invalid';KeyCreationTime='2020-01-01T00:00:00Z';RotateOnDate='2020-01-05T00:00:00Z';SelectorBeforeRotateOnDate='selector1';SelectorAfterRotateOnDate='selector2'}
    [pscustomobject]@{Name='tenant.onmicrosoft.com';Enabled=$true;Status='Valid';Selector1KeySize=1024;Selector2KeySize=1024;KeyCreationTime='2020-01-01T00:00:00Z';RotateOnDate='2020-01-05T00:00:00Z';SelectorBeforeRotateOnDate='selector1';SelectorAfterRotateOnDate='selector2'}
}
function Resolve-DnsName {
    [CmdletBinding()]
    param($Name,$Type,$Server,[switch]$DnsOnly,[switch]$NoHostsFile)
    $n = $Name.TrimEnd('.')
    if ($Type -eq 'CNAME') {
        $sel = $n.Split('.')[0]
        [pscustomobject]@{Name=$n;Type='CNAME';Section='Answer';NameHost="$sel.example.invalid"}
    } elseif ($n -eq 'example.com') {
        [pscustomobject]@{Name=$n;Type='TXT';Section='Answer';Strings=@('v=spf1 include:spf.protection.outlook.com -all')}
    } elseif ($n -eq '_dmarc.example.com') {
        [pscustomobject]@{Name=$n;Type='TXT';Section='Answer';Strings=@('v=DMARC1; p=none; rua=mailto:dmarc@example.com')}
    } elseif ($n -like 'selector*._domainkey.example.com') {
        $raw = $fixtures.spki2048
        [pscustomobject]@{Name=$n;Type='TXT';Section='Answer';Strings=@(('v=DKIM1; k=rsa; p='+$raw.Substring(0,200)), $raw.Substring(200))}
    }
}
$temp = Join-Path ([System.IO.Path]::GetTempPath()) ('email-auth-test-'+[guid]::NewGuid().ToString('N'))
try {
    $source = (Get-Content -Raw $sourcePath) -replace '(?im)^#Requires[^\r\n]*\r?\n',''
    & ([scriptblock]::Create($source)) -OutputPath $temp | Out-Null
    $csv = Import-Csv -LiteralPath (Get-ChildItem $temp -Filter 'EmailAuthentication-*.csv').FullName -Delimiter ';'
    $inventory = @(Import-Csv -LiteralPath (Get-ChildItem $temp -Filter 'DKIM-KeyInventory-*.csv').FullName -Delimiter ';')
    $html = Get-Content -Raw (Get-ChildItem $temp -Filter '*.html').FullName
    Assert-Equal $csv.DKIM 'KEYS_2048_READY' 'mock domain report'
    Assert-Equal $csv.Selector1BitsDns '2048' 'mock DNS key size'
    Assert-Equal $csv.DMARC 'MONITORING' 'mock DMARC'
    Assert-Equal $inventory.Count 2 'full inventory includes managed domain'
    Assert-Equal ($inventory | Where-Object Domain -eq 'tenant.onmicrosoft.com').Scope 'INVENTORY_ONLY' 'managed domain scope'
    Assert-Equal ($html -match 'DKIM key lifecycle') $true 'HTML dashboard'
    Assert-Equal ($html.Contains($fixtures.spki2048)) $false 'no full public key in report'
} finally { if (Test-Path $temp) { Remove-Item -LiteralPath $temp -Recurse -Force } }
Write-Host "All $passed assertions passed."

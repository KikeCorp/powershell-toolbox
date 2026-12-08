#Requires -Version 5.1
#Requires -Modules ExchangeOnlineManagement
<#
.SYNOPSIS
    Audits SPF, DKIM and DMARC configurations in Microsoft 365.

.DESCRIPTION
    Audit-EmailAuthentication is a read-only PowerShell tool designed
    to assess email authentication configurations in Exchange Online
    and compare tenant settings with publicly available DNS records.

    The script automatically retrieves accepted domains and performs
    authentication configuration checks using a configurable DNS resolver.

    SPF assessment includes:
        - SPF record discovery.
        - Duplicate SPF record detection.
        - Identification of the all mechanism.
        - Detection of the Microsoft 365 SPF include.
        - Counting of top-level DNS lookup mechanisms.

    DKIM assessment includes:
        - Exchange Online DKIM configuration inventory.
        - DKIM activation and configuration status.
        - Comparison of expected and published CNAME records.
        - Public key availability checks.
        - RSA public key structure inspection.
        - Measurement of public RSA key sizes from DNS.
        - Comparison of declared and observed key sizes.
        - Expected active and inactive selector identification.
        - Pending key rotation detection.
        - Scheduled rotation date reporting.
        - Tenant-reported key creation date and age.
        - Recommendations for migration to 2048-bit RSA keys.
        - Inventory of Microsoft-managed onmicrosoft.com domains.

    DMARC assessment includes:
        - Direct DMARC record discovery.
        - Published policy identification.
        - Subdomain and nonexistent domain policies.
        - SPF and DKIM alignment settings.
        - Aggregate report destinations.
        - RFC 9989 test mode detection.
        - Legacy pct parameter detection.

    The script generates:
        - A standalone HTML audit dashboard.
        - A detailed email authentication CSV report.
        - A separate tenant-wide DKIM key inventory CSV report.
        - Domain-specific findings and recommendations.

    The script operates in read-only mode.
    No Exchange Online settings or DNS records are modified.
    No automatic remediation or key rotation is performed.

.PARAMETER Domain
    Specifies one or more accepted domains to audit.

    By default, all eligible accepted domains are audited.

.PARAMETER DnsServer
    Specifies the DNS resolver used to query DNS records.

    Default value: 1.1.1.1

.PARAMETER OutputPath
    Specifies the directory where audit reports are generated.

    Default value: .\EmailAuthentication-Audit

.PARAMETER IncludeOnMicrosoft
    Includes Microsoft-managed onmicrosoft.com accepted domains
    in the SPF and direct DMARC DNS assessment.

    Custom-domain DKIM CNAME and public key checks are skipped
    for Microsoft-managed domains.

    The tenant-wide DKIM configuration inventory always includes
    all configurations returned by Exchange Online.

.EXAMPLE
    Connect-ExchangeOnline
    .\Audit-EmailAuthentication.ps1

    Audits all eligible accepted domains using the default DNS
    resolver and output directory.

.EXAMPLE
    .\Audit-EmailAuthentication.ps1 -Domain "example.com"

    Audits a single accepted domain.

.EXAMPLE
    .\Audit-EmailAuthentication.ps1 `
        -Domain "example.com","example.net"

    Audits multiple selected accepted domains.

.EXAMPLE
    .\Audit-EmailAuthentication.ps1 -DnsServer "8.8.8.8"

    Performs the audit using Google Public DNS.

.EXAMPLE
    .\Audit-EmailAuthentication.ps1 `
        -OutputPath "C:\Reports\EmailAuthentication"

    Generates all audit reports in the specified directory.

.EXAMPLE
    .\Audit-EmailAuthentication.ps1 -IncludeOnMicrosoft

    Includes Microsoft-managed accepted domains in the SPF
    and direct DMARC DNS assessment.

.EXAMPLE
    .\Audit-EmailAuthentication.ps1 `
        -DnsServer "1.1.1.1" `
        -OutputPath "C:\Reports\Microsoft365" `
        -IncludeOnMicrosoft

    Performs an extended audit using a custom DNS resolver,
    including Microsoft-managed accepted domains.

.NOTES
    Name        : Audit-EmailAuthentication.ps1
    Author      : KikeCorp
    Website     : https://kikecorp.eu/
    Repository  : https://github.com/KikeCorp/powershell-toolbox/tree/main/ExchangeOnline/Audit-EmailAuthentication
    Version     : 1.0.0-rc.1
    Requires    : Windows PowerShell 5.1 or PowerShell 7
    Platform    : Windows
    Module      : ExchangeOnlineManagement
    Dependency  : DnsClient
    Mode        : Read-only
    Output      : HTML, CSV
    Language    : English

    Required Exchange Online cmdlets:
        - Get-AcceptedDomain
        - Get-DkimSigningConfig

    An authenticated Exchange Online session is required before
    running the script.

    Appropriate Exchange Online RBAC permissions and access to
    an authorized DNS resolver are required.

    Validation:
        - 37 offline regression assertions passed.
        - Successfully tested against a real Microsoft 365 tenant.
        - RSA 1024-bit and 2048-bit key inspection validated.
        - Pending DKIM key rotation detection validated.
        - HTML and CSV report generation validated.

    Known limitations:
        - No recursive SPF evaluation.
        - No complete SPF or DMARC syntax validation.
        - No effective DMARC policy inheritance evaluation.
        - No DMARC aggregate report analysis.
        - No third-party DKIM selector discovery.
        - No cryptographic signature validation.
        - No actual message alignment or mail flow testing.
        - Active selector identification is inferred from
          Exchange Online rotation metadata.
        - DNS results may vary depending on the resolver.
        - Published records do not establish compliance.

    Audit reports may contain sensitive domain and tenant
    configuration information and should not be published
    without appropriate review and anonymization.

.LINK
    https://kikecorp.eu/

.LINK
    https://github.com/KikeCorp/powershell-toolbox/tree/main/ExchangeOnline/Audit-EmailAuthentication

.LINK
    https://learn.microsoft.com/en-us/defender-office-365/email-authentication-dkim-configure

.LINK
    https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/rotate-dkimsigningconfig

.LINK
    https://www.rfc-editor.org/rfc/rfc7208

.LINK
    https://www.rfc-editor.org/rfc/rfc6376

.LINK
    https://www.rfc-editor.org/rfc/rfc8301

.LINK
    https://www.rfc-editor.org/rfc/rfc9989
#>
[CmdletBinding()]
param(
    [string[]]$Domain,
    [string]$DnsServer = '1.1.1.1',
    [string]$OutputPath = '.\EmailAuthentication-Audit',
    [switch]$IncludeOnMicrosoft
)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Off # optional properties can be missing in Exchange Online output
$scriptVersion = '1.0.0-rc.1'
$asOfUtc = [DateTime]::UtcNow
if (-not (Get-Command Resolve-DnsName -ErrorAction SilentlyContinue)) {
    throw 'Resolve-DnsName is required. Run on Windows with the DnsClient module.'
}
function Normalize-DnsName([string]$Name) {
    $Name.Trim().TrimEnd('.').ToLowerInvariant()
}
function Get-DnsAnswer {
    param([string]$Name, [string]$Type)
    try {
        $answer = @(Resolve-DnsName -Name ($Name.TrimEnd('.') + '.') -Type $Type `
            -Server $DnsServer -DnsOnly -NoHostsFile -ErrorAction Stop |
            Where-Object { $_.Section -eq 'Answer' -and [string]$_.Type -eq $Type })
        $state = if ($answer.Count) { 'FOUND' } else { 'ABSENT' }
        [pscustomobject]@{ State = $state; Records = $answer; Error = '' }
    } catch {
        $id = $_.FullyQualifiedErrorId
        # NXDOMAIN / no records are not the same as timeout, SERVFAIL or REFUSED.
        $state = if ($id -match 'DNS_ERROR_RCODE_NAME_ERROR|DNS_INFO_NO_RECORDS') { 'ABSENT' } else { 'ERROR' }
        [pscustomobject]@{ State = $state; Records = @(); Error = $_.Exception.Message }
    }
}
function Get-TxtValues($Result) {
    foreach ($record in $Result.Records) { $record.Strings -join '' }
}
function Read-TagList([string]$Record) {
    $tags = @{}
    $duplicate = @()
    $invalid = @()
    foreach ($part in ($Record -split ';')) {
        if (-not $part.Trim()) { continue }
        if ($part -notmatch '^\s*([A-Za-z][A-Za-z0-9_]*)\s*=\s*(.*?)\s*$') { $invalid += $part; continue }
        $key = $Matches[1].ToLowerInvariant()
        $value = $Matches[2]
        if ($tags.ContainsKey($key)) { $duplicate += $key } else { $tags[$key] = $value }
    }
    [pscustomobject]@{ Tags = $tags; Duplicate = $duplicate; Invalid = $invalid }
}
# Microsoft documents key creation as UTC. Preserve explicit offsets; unspecified
# DateTime values and ISO strings without an offset are interpreted as UTC.
# Ambiguous/non-ISO strings are not used to infer an active selector.
function Convert-ExoDateUtc($Value) {
    if ($null -eq $Value -or [string]::IsNullOrWhiteSpace([string]$Value)) { return $null }
    if ($Value -is [DateTimeOffset]) { return $Value.UtcDateTime }
    if ($Value -is [DateTime]) {
        if ($Value.Kind -eq [DateTimeKind]::Unspecified) {
            return [DateTime]::SpecifyKind($Value, [DateTimeKind]::Utc)
        }
        return $Value.ToUniversalTime()
    }
    $raw = [string]$Value
    if ($raw -notmatch '^\d{4}-\d{2}-\d{2}(?:T| )\d{2}:\d{2}:\d{2}') { return $null }
    $parsed = [DateTimeOffset]::MinValue
    if ([DateTimeOffset]::TryParse($raw, [Globalization.CultureInfo]::InvariantCulture,
        [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$parsed)) { return $parsed.UtcDateTime }
    return $null
}
function Format-Utc($Value) {
    if ($null -ne $Value) { return $Value.ToString('yyyy-MM-dd HH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture) }
    return ''
}
function Get-KeyBits($Value) {
    $n = 0
    if ([int]::TryParse([string]$Value, [ref]$n) -and $n -gt 0) { return $n }
    return $null
}
function Get-DkimLifecycle {
    param($Config, [DateTime]$NowUtc)
    $created = Convert-ExoDateUtc $Config.KeyCreationTime
    $rotate = Convert-ExoDateUtc $Config.RotateOnDate
    $before = ([string]$Config.SelectorBeforeRotateOnDate).Trim().ToLowerInvariant()
    $after = ([string]$Config.SelectorAfterRotateOnDate).Trim().ToLowerInvariant()
    $s1Bits = Get-KeyBits $Config.Selector1KeySize
    $s2Bits = Get-KeyBits $Config.Selector2KeySize
    $active = ''; $inactive = ''; $phase = 'UNKNOWN'; $activeBits = $null; $inactiveBits = $null
    $enabled = $null
    if ($null -ne $Config) {
        if ([string]$Config.Enabled -eq 'True') { $enabled = $true }
        elseif ([string]$Config.Enabled -eq 'False') { $enabled = $false }
    }
    if ($null -eq $Config) { $phase = 'NOT_CONFIGURED' }
    elseif ($enabled -eq $false) { $phase = 'DISABLED' }
    elseif ($enabled -eq $true -and $null -ne $rotate -and $before -in @('selector1','selector2') -and
            $after -in @('selector1','selector2') -and $before -ne $after) {
        if ($NowUtc -lt $rotate) { $active = $before; $phase = 'PENDING' }
        else { $active = $after; $phase = 'NO_PENDING_ROTATION' }
        if ($active -eq 'selector1') { $inactive = 'selector2'; $activeBits = $s1Bits; $inactiveBits = $s2Bits }
        else { $inactive = 'selector1'; $activeBits = $s2Bits; $inactiveBits = $s1Bits }
    }
    $age = $null
    if ($null -ne $created -and $created -le $NowUtc) { $age = [int][Math]::Floor(($NowUtc - $created).TotalDays) }
    $sizeState = if ($null -eq $s1Bits -or $null -eq $s2Bits) { 'SIZE_UNKNOWN' }
        elseif ($s1Bits -lt 2048 -or $s2Bits -lt 2048) { 'UPGRADE_REVIEW' }
        else { 'BOTH_AT_LEAST_2048' }
    [pscustomobject]@{
        Enabled = $enabled; TenantStatus = [string]$Config.Status; Active = $active; Inactive = $inactive
        ActiveBits = $activeBits; InactiveBits = $inactiveBits; S1Bits = $s1Bits; S2Bits = $s2Bits
        Rotation = $phase; KeyCreatedUtc = Format-Utc $created; RotateOnUtc = Format-Utc $rotate
        KeyAgeDays = $age; Before = $before; After = $after; SizeState = $sizeState
        RawCreated = [string]$Config.KeyCreationTime; RawRotate = [string]$Config.RotateOnDate
    }
}
# Minimal DER reader for public RSA keys (SPKI with rsaEncryption OID or
# PKCS#1 RSAPublicKey). This measures the modulus; it does not verify signatures.
function Read-DerTlv {
    param([byte[]]$Bytes, [ref]$Offset, [int]$Limit)
    $pos = [int]$Offset.Value
    if ($pos -lt 0 -or $pos + 2 -gt $Limit -or $Limit -gt $Bytes.Length) { throw 'Truncated DER.' }
    $tag = [int]$Bytes[$pos]; $pos++
    $len = [long]$Bytes[$pos]; $pos++
    if ($len -ge 128) {
        $count = [int]($len -band 127)
        if ($count -lt 1 -or $count -gt 4 -or $pos + $count -gt $Limit -or $Bytes[$pos] -eq 0) { throw 'Invalid DER length.' }
        $len = 0
        for ($i = 0; $i -lt $count; $i++) { $len = $len * 256 + $Bytes[$pos]; $pos++ }
        if ($len -lt 128) { throw 'Non-minimal DER length.' }
    }
    if ($len -gt ($Limit - $pos)) { throw 'Truncated DER value.' }
    $end = [int]($pos + $len); $Offset.Value = $end
    [pscustomobject]@{ Tag = $tag; Start = $pos; End = $end; Length = [int]$len }
}
function Get-RsaPublicKeySize {
    param([string]$Base64)
    try {
        if ($Base64.Length -gt 32768) { throw 'Unexpected key length.' }
        $bytes = [Convert]::FromBase64String($Base64)
        $p = 0; $outer = Read-DerTlv $bytes ([ref]$p) $bytes.Length
        if ($outer.Tag -ne 48 -or $p -ne $bytes.Length) { throw 'Invalid outer sequence.' }
        $p = $outer.Start; $first = Read-DerTlv $bytes ([ref]$p) $outer.End
        if ($first.Tag -eq 48) {
            $algPos = $first.Start; $oid = Read-DerTlv $bytes ([ref]$algPos) $first.End
            if ($oid.Tag -ne 6 -or $oid.Length -ne 9 -or
                [BitConverter]::ToString($bytes, $oid.Start, $oid.Length) -ne '2A-86-48-86-F7-0D-01-01-01') { throw 'Not RSA SPKI.' }
            if ($algPos -lt $first.End) {
                $param = Read-DerTlv $bytes ([ref]$algPos) $first.End
                if ($param.Tag -ne 5 -or $param.Length -ne 0 -or $algPos -ne $first.End) { throw 'Invalid RSA parameters.' }
            }
            $bit = Read-DerTlv $bytes ([ref]$p) $outer.End
            if ($bit.Tag -ne 3 -or $bit.Length -lt 2 -or $bytes[$bit.Start] -ne 0 -or $p -ne $outer.End) { throw 'Invalid SPKI bit string.' }
            $p = $bit.Start + 1; $rsa = Read-DerTlv $bytes ([ref]$p) $bit.End
            if ($rsa.Tag -ne 48 -or $p -ne $bit.End) { throw 'Invalid RSA sequence.' }
            $p = $rsa.Start; $modulus = Read-DerTlv $bytes ([ref]$p) $rsa.End; $limit = $rsa.End
        } elseif ($first.Tag -eq 2) { $modulus = $first; $limit = $outer.End }
        else { throw 'Unrecognized RSA key.' }
        $exponent = Read-DerTlv $bytes ([ref]$p) $limit
        if ($modulus.Tag -ne 2 -or $modulus.Length -lt 1 -or $exponent.Tag -ne 2 -or
            $exponent.Length -lt 1 -or $p -ne $limit) { throw 'Invalid RSA integers.' }
        foreach ($integer in @($modulus, $exponent)) {
            if (($bytes[$integer.Start] -band 128) -ne 0 -or
                ($integer.Length -gt 1 -and $bytes[$integer.Start] -eq 0 -and ($bytes[($integer.Start + 1)] -band 128) -eq 0)) { throw 'Invalid positive DER integer.' }
            if ($integer.Length -eq 1 -and $bytes[$integer.Start] -eq 0) { throw 'Zero RSA integer.' }
        }
        $i = $modulus.Start
        if ($bytes[$i] -eq 0) { $i++ }
        $bits = ($modulus.End - $i - 1) * 8; $b = [int]$bytes[$i]
        while ($b -gt 0) { $bits++; $b = $b -shr 1 }
        return [pscustomobject]@{ State = 'RSA_PARSED'; Bits = $bits }
    } catch { return [pscustomobject]@{ State = 'KEY_PARSE_REVIEW'; Bits = $null } }
}
function Test-DkimSelector {
    param([string]$Name, [string]$Expected)
    $dns = Get-DnsAnswer -Name $Name -Type CNAME
    $actual = @($dns.Records | Where-Object { (Normalize-DnsName $_.Name) -eq (Normalize-DnsName $Name) } |
        ForEach-Object { Normalize-DnsName $_.NameHost })
    $key = Get-DnsAnswer -Name $Name -Type TXT
    $txt = @(Get-TxtValues $key)
    $keyState = $key.State; $bits = $null; $keyType = ''
    if ($key.State -eq 'FOUND') {
        $candidates = @($txt | Where-Object { $_ -match '(?i)(^|;)\s*p\s*=' })
        $keyState = 'REVIEW'
        if ($candidates.Count -eq 1) {
            $parsed = Read-TagList $candidates[0]
            if ($parsed.Duplicate.Count -eq 0 -and $parsed.Invalid.Count -eq 0) {
                $keyType = if ($parsed.Tags.ContainsKey('k')) { [string]$parsed.Tags['k'] } else { 'rsa' }
                $publicKey = ([string]$parsed.Tags['p']) -replace '\s',''
                if ($parsed.Tags.ContainsKey('v') -and $parsed.Tags['v'] -cne 'DKIM1') { $keyState = 'REVIEW' }
                elseif (-not $publicKey) { $keyState = 'REVOKED' }
                elseif ($publicKey -notmatch '^[A-Za-z0-9+/]+={0,2}$') { $keyState = 'KEY_PARSE_REVIEW' }
                elseif ($keyType -ne 'rsa') { $keyState = 'UNSUPPORTED_KEY_TYPE' }
                else { $rsa = Get-RsaPublicKeySize $publicKey; $keyState = $rsa.State; $bits = $rsa.Bits }
            }
        }
    }
    $state = if ($dns.State -eq 'ERROR') { 'DNS_ERROR' }
        elseif (-not $Expected) { 'NO_EXPECTED_VALUE' }
        elseif ($actual.Count -eq 0) { 'MISSING_CNAME' }
        elseif ($actual.Count -ne 1 -or $actual[0] -ne (Normalize-DnsName $Expected)) { 'CNAME_MISMATCH' }
        elseif ($keyState -eq 'ERROR') { 'DNS_ERROR' }
        elseif ($keyState -ne 'RSA_PARSED') { 'KEY_REVIEW' }
        else { 'PUBLISHED' }
    [pscustomobject]@{ State = $state; Actual = $actual -join ' | '; KeyState = $keyState; Bits = $bits; KeyType = $keyType
        Error = @(@($dns.Error, $key.Error) | Where-Object { $_ }) -join ' | ' }
}
function New-SkippedSelector {
    [pscustomobject]@{ State = 'NOT_CHECKED'; Actual = ''; KeyState = 'NOT_CHECKED'; Bits = $null; KeyType = ''; Error = '' }
}
function Get-DkimAssessment {
    param($Life, $S1, $S2, [bool]$Managed, [bool]$Configured)
    if (-not $Configured) { return 'NOT_CONFIGURED_IN_EXO' }
    if ($Life.Enabled -eq $false) { return 'DISABLED_IN_EXO' }
    if ($Life.Enabled -ne $true -or $Life.TenantStatus -ne 'Valid') { return 'EXO_STATUS_REVIEW' }
    if ($Managed) { return 'MANAGED_DOMAIN_REVIEW' }
    if (-not $Life.Active) { return 'ACTIVE_SELECTOR_UNKNOWN' }
    $active = if ($Life.Active -eq 'selector1') { $S1 } else { $S2 }
    $inactive = if ($Life.Active -eq 'selector1') { $S2 } else { $S1 }
    if ($active.State -eq 'DNS_ERROR') { return 'ACTIVE_DNS_ERROR' }
    if ($active.State -in @('MISSING_CNAME','CNAME_MISMATCH','NO_EXPECTED_VALUE')) { return 'ACTIVE_CNAME_REVIEW' }
    if ($active.KeyState -eq 'ABSENT') { return 'ACTIVE_KEY_MISSING' }
    if ($active.State -ne 'PUBLISHED') { return 'ACTIVE_KEY_REVIEW' }
    if ($null -ne $Life.ActiveBits -and $active.Bits -ne $Life.ActiveBits) { return 'KEY_SIZE_MISMATCH' }
    if ($inactive.State -eq 'DNS_ERROR') { return 'INACTIVE_DNS_ERROR' }
    if ($inactive.State -in @('MISSING_CNAME','CNAME_MISMATCH','NO_EXPECTED_VALUE')) { return 'INACTIVE_CNAME_REVIEW' }
    if ($inactive.KeyState -eq 'ABSENT') {
        if ($Life.Rotation -eq 'PENDING') { return 'PENDING_KEY_MISSING' }
        return 'INACTIVE_KEY_MISSING'
    }
    if ($inactive.State -ne 'PUBLISHED') { return 'INACTIVE_KEY_REVIEW' }
    if (($null -ne $Life.S1Bits -and $S1.Bits -ne $Life.S1Bits) -or
        ($null -ne $Life.S2Bits -and $S2.Bits -ne $Life.S2Bits)) { return 'KEY_SIZE_MISMATCH' }
    if ($Life.Rotation -eq 'PENDING') { return 'ROTATION_PENDING' }
    if ($Life.SizeState -eq 'BOTH_AT_LEAST_2048' -and $S1.Bits -ge 2048 -and $S2.Bits -ge 2048) { return 'KEYS_2048_READY' }
    return 'CONFIG_AND_DNS_PRESENT'
}
function Get-DkimRecommendation {
    param([string]$State, $Life)
    $actions = @(switch ($State) {
        'NOT_CONFIGURED_IN_EXO' { 'Review actual sending usage before configuring custom DKIM.' }
        'DISABLED_IN_EXO' { 'Review actual sending usage before enabling custom DKIM.' }
        'EXO_STATUS_REVIEW' { 'Review the Exchange Online DKIM status.' }
        'MANAGED_DOMAIN_REVIEW' { 'Review Microsoft-managed signing separately; custom CNAME checks skipped.' }
        'ACTIVE_SELECTOR_UNKNOWN' { 'Review rotation metadata and confirm the selector in real message headers.' }
        'ACTIVE_DNS_ERROR' { 'Repeat DNS checks with an approved resolver; absence is not established.' }
        'ACTIVE_CNAME_REVIEW' { 'Check the active selector CNAME against Exchange Online.' }
        'ACTIVE_KEY_MISSING' { 'Investigate the missing active public key promptly; verify external message headers.' }
        'ACTIVE_KEY_REVIEW' { 'Investigate the active public key record and real DKIM results.' }
        'INACTIVE_DNS_ERROR' { 'Repeat inactive selector DNS check before rotation.' }
        'INACTIVE_CNAME_REVIEW' { 'Correct or verify inactive selector CNAME before rotation.' }
        'INACTIVE_KEY_MISSING' { 'Inactive public key absent; active key is published. Review before rotation; not proof of a signing failure.' }
        'PENDING_KEY_MISSING' { 'Next selector key absent during rotation; recheck propagation before scheduled switch.' }
        'INACTIVE_KEY_REVIEW' { 'Review inactive key record before rotation.' }
        'KEY_SIZE_MISMATCH' { 'Compare observed RSA modulus sizes with declared sizes; recheck cache and rotation.' }
        'ROTATION_PENDING' { 'Wait for scheduled switch; verify DNS and external DKIM results before another rotation.' }
        'KEYS_2048_READY' { 'Both declared and observed RSA keys are at least 2048 bits; verify message authentication separately.' }
        default { 'Review real message authentication; DNS publication is not compliance.' }
    })
    if ($Life.Enabled -eq $true -and $Life.SizeState -eq 'UPGRADE_REVIEW') {
        $actions += 'Review upgrade to 2048-bit RSA; Microsoft updates one selector per rotation.'
    }
    if ($Life.Rotation -eq 'PENDING' -and $State -ne 'ROTATION_PENDING') { $actions += 'Rotation pending; do not start a second rotation before the switch.' }
    if ($Life.SizeState -eq 'SIZE_UNKNOWN' -and $Life.Enabled -eq $true) { $actions += 'One or both declared key sizes are unknown.' }
    return ($actions -join ' ')
}
# Fail rather than report every domain as missing if tenant enumeration fails.
$accepted = @(Get-AcceptedDomain -ErrorAction Stop)
$dkimConfigs = @(Get-DkimSigningConfig -ErrorAction Stop)
$dkimByName = @{}
foreach ($config in $dkimConfigs) { $dkimByName[(Normalize-DnsName ([string]$config.Name))] = $config }
$requestedNames = @($Domain | ForEach-Object { if ($_){ Normalize-DnsName $_ } })
$selected = @($accepted | Where-Object {
    $name = Normalize-DnsName ([string]$_.DomainName)
    ($IncludeOnMicrosoft -or $name -notlike '*.onmicrosoft.com') -and
    (-not $requestedNames.Count -or $name -in $requestedNames)
} | Sort-Object DomainName)
if (-not $selected.Count) { throw 'No accepted domain matches the selected scope.' }
foreach ($requested in $Domain) {
    if ((Normalize-DnsName $requested) -notin @($selected | ForEach-Object { Normalize-DnsName ([string]$_.DomainName) })) {
        Write-Warning "Domain not selected: $requested (not accepted or excluded)."
    }
}
$results = @(foreach ($entry in $selected) {
    $name = Normalize-DnsName ([string]$entry.DomainName)
    Write-Host "Auditing $name ..."
    $notes = @()
    # SPF: direct TXT record only; DNS terms count is NOT the RFC lookup budget.
    $spfDns = Get-DnsAnswer -Name $name -Type TXT
    $spf = @(Get-TxtValues $spfDns | Where-Object { $_ -match '^v=spf1(?:\s|$)' })
    $spfTerms = $null; $spfAll = ''; $spfM365 = $false
    $spfState = if ($spfDns.State -eq 'ERROR') { 'DNS_ERROR' }
        elseif ($spf.Count -eq 0) { 'MISSING' }
        elseif ($spf.Count -gt 1) { 'MULTIPLE' }
        else {
            $tokens = @($spf[0] -split '\s+' | Select-Object -Skip 1)
            $spfTerms = @($tokens | Where-Object { $_ -match '^[+?~-]?(?:include:|a(?:[:/]|$)|mx(?:[:/]|$)|ptr(?:[:/]|$)|exists:)|^redirect=' }).Count
            $spfAll = @($tokens | Where-Object { $_ -match '^[+?~-]?all$' }) -join ' '
            $spfM365 = @($tokens | Where-Object { $_ -match '^\+?include:spf\.protection\.outlook\.com$' }).Count -gt 0
            if ($spfAll -match '^\+?all$') { 'PERMISSIVE' }
            elseif ($spfAll -ne '-all') { 'REVIEW' }
            else { 'PRESENT' }
        }
    if ($spfDns.Error -and $spfDns.State -eq 'ERROR') { $notes += "SPF DNS: $($spfDns.Error)" }
    # DMARC: only a record published directly at _dmarc.<domain>.
    $dmDns = Get-DnsAnswer -Name "_dmarc.$name" -Type TXT
    $dm = @(Get-TxtValues $dmDns | Where-Object { $_ -cmatch '^v\s*=\s*DMARC1\s*(;|$)' })
    $policy = ''; $rua = ''; $adkim = ''; $aspf = ''; $sp = ''; $np = ''; $testMode = ''; $legacyPct = $false
    $dmState = if ($dmDns.State -eq 'ERROR') { 'DNS_ERROR' }
        elseif ($dm.Count -eq 0) { 'NO_DIRECT_RECORD' }
        elseif ($dm.Count -gt 1) { 'MULTIPLE' }
        else {
            $parsed = Read-TagList $dm[0]; $t = $parsed.Tags
            $policy = if ($t.ContainsKey('p')) { [string]$t['p'] } else { 'none' }
            if (-not $t.ContainsKey('p')) { $notes += 'No explicit p tag; RFC 9989 defaults to none. Publish p explicitly for compatibility.' }
            $testMode = if ($t.ContainsKey('t')) { [string]$t['t'] } else { 'n' }
            $rua = [string]$t['rua']; $sp = [string]$t['sp']; $np = [string]$t['np']
            $adkim = if ($t.ContainsKey('adkim')) { [string]$t['adkim'] } else { 'r' }
            $aspf = if ($t.ContainsKey('aspf')) { [string]$t['aspf'] } else { 'r' }
            $legacyPct = $t.ContainsKey('pct')
            if ($parsed.Duplicate.Count -or $parsed.Invalid.Count -or $policy -notin @('none','quarantine','reject') -or
                $adkim -notin @('r','s') -or $aspf -notin @('r','s') -or $testMode -notin @('y','n') -or
                ($t.ContainsKey('sp') -and $sp -notin @('none','quarantine','reject')) -or
                ($t.ContainsKey('np') -and $np -notin @('none','quarantine','reject'))) { 'REVIEW' }
            elseif ($policy -eq 'none') { 'MONITORING' }
            elseif ($testMode -eq 'y') { 'TEST_MODE' }
            else { 'ENFORCEMENT' }
        }
    if ($dmDns.Error -and $dmDns.State -eq 'ERROR') { $notes += "DMARC DNS: $($dmDns.Error)" }
    if ($legacyPct) { $notes += 'Legacy DMARC pct tag: removed by RFC 9989.' }
    if ($dm.Count -eq 1 -and -not $rua) { $notes += 'No rua aggregate-report destination on direct record.' }
    if ($dmState -eq 'NO_DIRECT_RECORD') { $notes += 'Parent-domain policy and DNS tree walk not evaluated.' }
    $config = $dkimByName[$name]
    $life = Get-DkimLifecycle -Config $config -NowUtc $asOfUtc
    $expected1 = [string]$config.Selector1CNAME; $expected2 = [string]$config.Selector2CNAME
    $managed = $name -like '*.onmicrosoft.com'
    if ($managed) {
        $s1 = New-SkippedSelector; $s2 = New-SkippedSelector
        $notes += 'Microsoft-managed domain: custom selector CNAME and key DNS checks skipped.'
    } else {
        $s1 = Test-DkimSelector -Name "selector1._domainkey.$name" -Expected $expected1
        $s2 = Test-DkimSelector -Name "selector2._domainkey.$name" -Expected $expected2
    }
    $dkimState = Get-DkimAssessment -Life $life -S1 $s1 -S2 $s2 -Managed $managed -Configured ($null -ne $config)
    $activeResult = $null; $inactiveResult = $null
    if ($life.Active -eq 'selector1') { $activeResult = $s1; $inactiveResult = $s2 }
    elseif ($life.Active -eq 'selector2') { $activeResult = $s2; $inactiveResult = $s1 }
    if ($s1.Error) { $notes += "Selector1: $($s1.Error)" }
    if ($s2.Error) { $notes += "Selector2: $($s2.Error)" }
    if ($config -and $life.Rotation -eq 'UNKNOWN') { $notes += 'Rotation metadata incomplete or ambiguous; active selector not inferred.' }
    $recommendation = Get-DkimRecommendation -State $dkimState -Life $life
    [pscustomobject][ordered]@{
        Domain = $name; DomainType = [string]$entry.DomainType
        SPF = $spfState; SPFRecord = $spf -join ' | '; SPFTopLevelDnsTerms = $spfTerms
        SPFAll = $spfAll; SPFDirectM365Include = $spfM365
        DKIM = $dkimState; DKIMEnabled = $life.Enabled
        DKIMTenantStatus = $life.TenantStatus; ActiveSelectorExpected = $life.Active; InactiveSelector = $life.Inactive
        ActiveKeyState = [string]$activeResult.KeyState; InactiveKeyState = [string]$inactiveResult.KeyState
        ActiveKeyBitsDeclared = $life.ActiveBits; ActiveKeyBitsDns = $activeResult.Bits
        Rotation = $life.Rotation; KeyCreationUtc = $life.KeyCreatedUtc; RotateOnUtc = $life.RotateOnUtc
        KeyAgeDays = $life.KeyAgeDays; SelectorBeforeRotate = $life.Before; SelectorAfterRotate = $life.After
        KeyCreationRaw = $life.RawCreated; RotateOnRaw = $life.RawRotate; DKIMKeySizeAssessment = $life.SizeState
        Selector1 = $s1.State; Selector1Expected = $expected1; Selector1Actual = $s1.Actual; Selector1Key = $s1.KeyState; Selector1BitsDeclared = $life.S1Bits; Selector1BitsDns = $s1.Bits; Selector1KeyType = $s1.KeyType
        Selector2 = $s2.State; Selector2Expected = $expected2; Selector2Actual = $s2.Actual; Selector2Key = $s2.KeyState; Selector2BitsDeclared = $life.S2Bits; Selector2BitsDns = $s2.Bits; Selector2KeyType = $s2.KeyType
        DMARC = $dmState; DMARCRecord = $dm -join ' | '; Policy = $policy; SubdomainPolicy = $sp; NonexistentPolicy = $np; DMARCTestMode = $testMode
        DKIMAlignment = $adkim; SPFAlignment = $aspf; AggregateReports = $rua; LegacyPct = $legacyPct
        Recommendation = $recommendation
        Notes = $notes -join ' | '
    }
})
# Independent tenant-wide DKIM inventory, including Microsoft-managed domains
# and configurations outside the selected DNS audit scope.
$auditedNames = @($results | ForEach-Object { $_.Domain })
$acceptedNames = @($accepted | ForEach-Object { Normalize-DnsName ([string]$_.DomainName) })
$inventory = @(foreach ($config in ($dkimConfigs | Sort-Object Name)) {
    $n = Normalize-DnsName ([string]$config.Name)
    $life = Get-DkimLifecycle -Config $config -NowUtc $asOfUtc
    $scope = if ($n -in $auditedNames) { 'AUDITED' } else { 'INVENTORY_ONLY' }
    [pscustomobject][ordered]@{
        Domain = $n; Scope = $scope; AcceptedDomain = ($n -in $acceptedNames); MicrosoftManaged = ($n -like '*.onmicrosoft.com')
        Enabled = $life.Enabled; TenantStatus = $life.TenantStatus; ActiveSelectorExpected = $life.Active
        Selector1BitsDeclared = $life.S1Bits; Selector2BitsDeclared = $life.S2Bits; ActiveBitsDeclared = $life.ActiveBits
        KeySizeAssessment = $life.SizeState; Rotation = $life.Rotation; KeyCreationUtc = $life.KeyCreatedUtc
        RotateOnUtc = $life.RotateOnUtc; KeyAgeDays = $life.KeyAgeDays; SelectorBeforeRotate = $life.Before
        SelectorAfterRotate = $life.After; KeyCreationRaw = $life.RawCreated; RotateOnRaw = $life.RawRotate
    }
})
$null = New-Item -ItemType Directory -Path $OutputPath -Force
$stamp = Get-Date -Format 'yyyyMMdd-HHmmssfff'
$csvPath = Join-Path $OutputPath "EmailAuthentication-$stamp.csv"
$htmlPath = Join-Path $OutputPath "EmailAuthentication-$stamp.html"
$inventoryPath = Join-Path $OutputPath "DKIM-KeyInventory-$stamp.csv"
function Export-SafeCsv($Rows, [string]$Path) {
    $safeRows = foreach ($r in $Rows) {
        $safe = [ordered]@{}
        foreach ($prop in $r.PSObject.Properties) {
            $value = $prop.Value
            if ($value -is [string] -and $value -match '^\s*[=+@-]') { $value = "'" + $value }
            $safe[$prop.Name] = $value
        }
        [pscustomobject]$safe
    }
    if (@($Rows).Count -gt 0) { $safeRows | Export-Csv -LiteralPath $Path -Delimiter ';' -Encoding UTF8 -NoTypeInformation }
    else { 'Domain;Scope;AcceptedDomain;MicrosoftManaged;Enabled;TenantStatus;ActiveSelectorExpected;Selector1BitsDeclared;Selector2BitsDeclared;ActiveBitsDeclared;KeySizeAssessment;Rotation;KeyCreationUtc;RotateOnUtc;KeyAgeDays;SelectorBeforeRotate;SelectorAfterRotate;KeyCreationRaw;RotateOnRaw' | Set-Content -LiteralPath $Path -Encoding UTF8 }
}
Export-SafeCsv -Rows $results -Path $csvPath
Export-SafeCsv -Rows $inventory -Path $inventoryPath
function ConvertTo-EncodedHtml($Value) { return [System.Net.WebUtility]::HtmlEncode([string]$Value) }
function Get-StateClass([string]$Value) {
    if ($Value -in @('KEYS_2048_READY','CONFIG_AND_DNS_PRESENT','PUBLISHED','RSA_PARSED','PRESENT','BOTH_AT_LEAST_2048','Valid')) { return 'good' }
    if ($Value -in @('ACTIVE_KEY_MISSING','ACTIVE_CNAME_REVIEW','ACTIVE_KEY_REVIEW','MULTIPLE','PERMISSIVE','PENDING_KEY_MISSING')) { return 'alert' }
    if ($Value -in @('ROTATION_PENDING','PENDING','INACTIVE_KEY_MISSING','MONITORING','NO_PENDING_ROTATION','MANAGED_DOMAIN_REVIEW','INVENTORY_ONLY','NOT_CHECKED','AUDITED')) { return 'info' }
    if ($Value -match 'REVIEW|ERROR|MISSING|UNKNOWN|DISABLED|MISMATCH|TEST_MODE|NO_DIRECT_RECORD|NOT_CONFIGURED') { return 'review' }
    return ''
}
function New-HtmlTable($Rows, [string[]]$Columns) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<div class="scroll"><table><thead><tr>')
    foreach ($c in $Columns) { [void]$sb.Append('<th>' + (ConvertTo-EncodedHtml $c) + '</th>') }
    [void]$sb.Append('</tr></thead><tbody>')
    foreach ($r in $Rows) {
        [void]$sb.Append('<tr>')
        foreach ($c in $Columns) {
            $v = [string]$r.$c; $class = Get-StateClass $v
            [void]$sb.Append('<td><span class="' + $class + '">' + (ConvertTo-EncodedHtml $v) + '</span></td>')
        }
        [void]$sb.Append('</tr>')
    }
    if (@($Rows).Count -eq 0) { [void]$sb.Append('<tr><td colspan="' + $Columns.Count + '">No results</td></tr>') }
    [void]$sb.Append('</tbody></table></div>'); return $sb.ToString()
}
function New-Kpi([string]$Label, [string]$Value) { '<div class="kpi"><div class="number">' + (ConvertTo-EncodedHtml $Value) + '</div><div>' + (ConvertTo-EncodedHtml $Label) + '</div></div>' }
$enabledCount = @($inventory | Where-Object Enabled -eq $true).Count
$modernCount = @($inventory | Where-Object KeySizeAssessment -eq 'BOTH_AT_LEAST_2048').Count
$pendingCount = @($inventory | Where-Object Rotation -eq 'PENDING').Count
$allBits = @(foreach ($i in $inventory) { $i.Selector1BitsDeclared; $i.Selector2BitsDeclared })
$smallCount = @($allBits | Where-Object { $null -ne $_ -and $_ -lt 2048 }).Count
$largeCount = @($allBits | Where-Object { $null -ne $_ -and $_ -ge 2048 }).Count
$unknownCount = $inventory.Count * 2 - $smallCount - $largeCount
$css = @'
<style>
:root{color-scheme:light}*{box-sizing:border-box}body{font-family:Segoe UI,Arial,sans-serif;margin:0;color:#202d3b;background:#f1f5f9;font-size:14px}.page{max-width:1600px;margin:auto;padding:28px}header{background:#12304c;color:white;border-radius:12px;padding:26px 30px}h1{font-size:28px;margin:0 0 8px}h2{font-size:20px;margin:26px 0 10px}h3{margin:0 0 12px}.meta{color:#dbe9f5;margin:0}.note{padding:14px 18px;background:#fff;border-left:4px solid #4779a8;border-radius:6px;line-height:1.55}.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:12px;margin:18px 0}.kpi{background:white;border:1px solid #d5dfe9;border-radius:9px;padding:17px;color:#40576c}.number{font-size:29px;font-weight:650;color:#12304c}.scroll{overflow-x:auto;border:1px solid #d5dfe9;border-radius:8px;background:white}table{border-collapse:collapse;width:100%;font-size:13px}th,td{text-align:left;padding:10px 12px;border-bottom:1px solid #e1e7ef;vertical-align:top;overflow-wrap:anywhere}th{background:#e5edf5;color:#12304c;white-space:nowrap}tr:last-child td{border-bottom:0}tr:nth-child(even){background:#f8fafc}.good,.alert,.info,.review{display:inline-block;font-weight:600;padding:3px 6px;border-radius:4px}.good{color:#14532d;background:#dcfce7}.alert{color:#991b1b;background:#fee2e2}.info{color:#1e40af;background:#dbeafe}.review{color:#92400e;background:#fef3c7}details{background:#fff;margin:12px 0;border:1px solid #d5dfe9;border-radius:8px;padding:14px}summary{font-weight:600;color:#12304c;cursor:pointer;margin-bottom:8px}.detail th{width:26%}.detail td{word-break:break-word}footer{margin-top:24px;color:#526678;font-size:12px}@media print{body{background:white}.page{padding:0}header{color:#12304c;background:white}.meta{color:#12304c}.scroll{overflow:visible}table{font-size:10px}th{white-space:normal}details{break-inside:avoid}}
</style>
'@
$body = @('<main class="page"><header><h1>Microsoft 365 - Email authentication audit</h1>',
    ('<p class="meta">Version ' + (ConvertTo-EncodedHtml $scriptVersion) + ' | Snapshot ' + (ConvertTo-EncodedHtml (Format-Utc $asOfUtc)) + ' | DNS resolver ' + (ConvertTo-EncodedHtml $DnsServer) + '</p></header>'),
    '<p class="note">Read-only configuration snapshot. DNS results are resolver-dependent. Active selector is inferred from Exchange Online rotation metadata, not from a real message. RSA size is measured from public key DER where supported; cryptographic validity and signatures are not tested. No recursive SPF, effective DMARC inheritance or message alignment evaluation. Publication does not establish compliance.</p>',
    '<h2>Domain overview</h2><div class="kpis">',
    (New-Kpi 'Audited domains' ([string]$results.Count)),
    (New-Kpi 'SPF present (-all)' ([string](@($results | Where-Object SPF -eq 'PRESENT').Count))),
    (New-Kpi 'DMARC monitoring' ([string](@($results | Where-Object DMARC -eq 'MONITORING').Count))),
    (New-Kpi 'Both keys >=2048 (declared + DNS)' ([string](@($results | Where-Object DKIM -eq 'KEYS_2048_READY').Count))), '</div>',
    (New-HtmlTable $results @('Domain','DomainType','SPF','DKIM','ActiveSelectorExpected','ActiveKeyBitsDeclared','ActiveKeyBitsDns','Rotation','DMARC','Policy')),
    '<h2>DKIM key lifecycle - tenant-wide inventory</h2>',
    '<p>All DKIM configurations returned by Exchange Online, including those outside the DNS audit scope. Sizes here are tenant declarations only; counts include disabled configurations. Microsoft-managed domains require separate review.</p><div class="kpis">',
    (New-Kpi 'DKIM configurations' ([string]$inventory.Count)), (New-Kpi 'Enabled' ([string]$enabledCount)),
    (New-Kpi 'Both declared keys >=2048' ([string]$modernCount)), (New-Kpi 'Pending rotations (inferred)' ([string]$pendingCount)),
    (New-Kpi 'Declared keys <2048' ([string]$smallCount)), (New-Kpi 'Declared keys >=2048' ([string]$largeCount)),
    (New-Kpi 'Unknown declared sizes' ([string]$unknownCount)), '</div>',
    (New-HtmlTable $inventory @('Domain','Scope','MicrosoftManaged','Enabled','TenantStatus','Selector1BitsDeclared','Selector2BitsDeclared','ActiveSelectorExpected','Rotation','RotateOnUtc','KeyAgeDays','KeySizeAssessment')),
    '<h2>Domain findings and recommendations</h2>',
    (New-HtmlTable $results @('Domain','DKIM','DKIMKeySizeAssessment','Recommendation','Notes')),
    '<h2>Detailed evidence</h2>')
foreach ($r in $results) {
    $body += '<details open><summary>' + (ConvertTo-EncodedHtml $r.Domain) + '</summary><div class="detail">'
    $pairs = @($r.PSObject.Properties | ForEach-Object { [pscustomobject]@{ Field = $_.Name; Value = $_.Value } })
    $body += New-HtmlTable $pairs @('Field','Value')
    $body += '</div></details>'
}
$body += '<footer>Audit-EmailAuthentication | Keep reports private: they contain actual domain and tenant DNS information.</footer></main>'
$html = '<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Email authentication audit</title>' + $css + '</head><body>' + ($body -join "`n") + '</body></html>'
$html | Set-Content -LiteralPath $htmlPath -Encoding UTF8
Write-Host "CSV : $csvPath"
Write-Host "DKIM: $inventoryPath"
Write-Host "HTML: $htmlPath"
$results | Format-Table Domain,SPF,DKIM,ActiveSelectorExpected,Rotation,DMARC,Policy -AutoSize

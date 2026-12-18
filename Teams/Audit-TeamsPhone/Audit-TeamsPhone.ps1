#requires -Version 7.2
<#
.SYNOPSIS
Creates a French, offline Teams Phone configuration report (1.0.0-rc.1).
.DESCRIPTION
Connect with Connect-MicrosoftTeams first. No tenant writes. Protect the report.
Requires read access to Teams users, numbers, voice apps, routing and policies.
.PARAMETER OutputDirectory
Existing protected folder. Defaults to the current file system directory.
.EXAMPLE
./Audit-TeamsPhone.ps1 -OutputDirectory C:\Reports
#>
[CmdletBinding()]
param([Alias('Dossier')][string]$OutputDirectory = '.')
$ErrorActionPreference = 'Stop'
if (!(Test-Path -LiteralPath $OutputDirectory -PathType Container)) { throw 'Output directory not found.' }
$start = Get-Date
$sections = [ordered]@{}
$reviews = [Collections.Generic.List[object]]::new()

function Read-AuditPage([string]$Command, [string]$Limit, [int]$Size, [string]$Key) {
    $offset = 0
    $seen = @{}
    do {
        $params = @{ Skip = $offset; ErrorAction = 'Stop' }
        $params[$Limit] = $Size
        $page = @(& $Command @params)
        if (!$page.Count) { break }
        foreach ($row in $page) {
            $id = [string]$row.$Key
            if (!$id -or $seen.ContainsKey($id)) { throw "$Command : duplicate or missing key at offset $offset. Retry the audit." }
            $seen[$id] = $true
        }
        $page
        $offset += $page.Count
    } while ($page.Count -eq $Size)
}

function Add-AuditReview($objet, $detail) {
    $reviews.Add([pscustomobject]@{Objet=$objet; Observation=$detail})
}

# Arrêt sur erreur pour ne pas assimiler un refus d'accès à une liste vide.
$numbers = @(Read-AuditPage Get-CsPhoneNumberAssignment Top 1000 TelephoneNumber)
$aa = @(Read-AuditPage Get-CsAutoAttendant First 100 Identity)
$cq = @(Read-AuditPage Get-CsCallQueue First 100 Identity)
$routes = @(Get-CsOnlineVoiceRoute)
$policies = @(Get-CsOnlineVoiceRoutingPolicy)
$gateways = @(Get-CsOnlinePSTNGateway | ForEach-Object {
    $name = if ($_.Fqdn) { $_.Fqdn } else { $_.Identity }
    if (!$name) { throw "SBC sans FQDN ni identité." }
    [pscustomobject]@{Identity=[string]$name; Enabled=$_.Enabled; SipSignalingPort=$_.SipSignalingPort}
})
$usage = @(Get-CsOnlinePstnUsage)
$plans = @(Get-CsTenantDialPlan)
$resources = @(Get-CsOnlineUser -AccountType ResourceAccount -Properties UserPrincipalName)
$accounts = @{}
foreach ($item in $numbers) {
    if ($item.AssignedPstnTargetId) { $accounts[[string]$item.AssignedPstnTargetId] = $null }
}
$sections['Utilisateurs voix'] = @(Get-CsOnlineUser -AccountType User -Properties UserPrincipalName,EnterpriseVoiceEnabled,LineURI | ForEach-Object {
    $assigned = $accounts.ContainsKey([string]$_.Identity)
    if ($assigned) { $accounts[[string]$_.Identity] = $_.UserPrincipalName }
    if ($assigned -or $_.EnterpriseVoiceEnabled -or $_.LineURI) {
        $_ | Select-Object UserPrincipalName,Identity,AccountEnabled,EnterpriseVoiceEnabled,LineURI
    }
})
foreach ($item in $resources) { $accounts[[string]$item.Identity] = $item.UserPrincipalName }
$sections['Numéros'] = @(foreach ($item in $numbers) {
    $id = [string]$item.AssignedPstnTargetId
    $upn = $accounts[$id]
    if ($id -and !$upn) { $upn = 'Cible non résolue'; Add-AuditReview $item.TelephoneNumber $upn }
    [pscustomobject]@{Numéro=$item.TelephoneNumber; Type=$item.NumberType; État=$item.PstnAssignmentStatus; Cible=$id; UPN=$upn}
})
$sections['Comptes de ressources'] = @($resources | Select-Object DisplayName,UserPrincipalName,Identity)
$sections['Standards'] = @(foreach ($a in $aa) {
    [pscustomobject]@{Name=$a.Name; Identity=$a.Identity; Comptes=($a.ApplicationInstances -join ' | '); Fuseau=$a.TimeZoneId; Langue=$a.LanguageId}
})
$sections['Menus'] = @(foreach ($a in $aa) {
    foreach ($flow in (@($a.DefaultCallFlow) + @($a.CallFlows))) {
        foreach ($option in $flow.Menu.MenuOptions) {
            [pscustomobject]@{Standard=$a.Name; Identity=$a.Identity; Flux=$flow.Name; Touche=$option.DtmfResponse; Action=$option.Action; Type=$option.CallTarget.Type; Destination=$option.CallTarget.Id}
        }
    }
})
$sections['Files'] = @(foreach ($q in $cq) {
    [pscustomobject]@{Name=$q.Name; Identity=$q.Identity; Comptes=($q.ApplicationInstances -join ' | '); Distribution=$q.RoutingMethod; Seuil=$q.OverflowThreshold; Débordement=$q.OverflowAction; DélaiSecondes=$q.TimeoutThreshold; Expiration=$q.TimeoutAction; SansAgent=$q.NoAgentAction}
})
$sections['Stratégies d''appel'] = @(Get-CsTeamsCallingPolicy | Select-Object Identity,AllowPrivateCalling,AllowCallForwardingToPhone,AllowDelegation,AllowVoicemail)
$sections['Notifications d''urgence'] = @(Get-CsTeamsEmergencyCallingPolicy | Select-Object Identity,NotificationMode,ExternalLocationLookupMode)
$sections['Routage d''urgence'] = @(foreach ($e in Get-CsTeamsEmergencyCallRoutingPolicy) {
    [pscustomobject]@{Stratégie=$e.Identity; Numéros=($e.EmergencyNumbers | ConvertTo-Json -Depth 5 -Compress); AllowEnhancedEmergencyServices=$e.AllowEnhancedEmergencyServices}
})
$sections['Plans de numérotation'] = @(foreach ($plan in $plans) {
    $rules = $plan.NormalizationRules
    if ($null -eq $rules) { $rules = $plan.NormalizationRule }
    if (!$rules) { [pscustomobject]@{Plan=$plan.Identity; Règle='Non remontée'; Motif=''; Traduction=''} }
    foreach ($rule in $rules) {
        [pscustomobject]@{Plan=$plan.Identity; Règle=$rule.Name; Motif=$rule.Pattern; Traduction=$rule.Translation}
    }
})
$sections['SBC'] = @($gateways | Select-Object Identity,Enabled,SipSignalingPort)
$sections['Usages PSTN'] = @(foreach ($u in $usage) {
    [pscustomobject]@{Identity=$u.Identity; Usage=($u.Usage -join ' | ')}
})
$sections['Stratégies vocales'] = @(foreach ($p in $policies) {
    [pscustomobject]@{Stratégie=$p.Identity; Usages=($p.OnlinePstnUsages -join ' | ')}
})
$sections['Routes vocales'] = @(foreach ($r in $routes) {
    [pscustomobject]@{Route=$r.Identity; Priorité=$r.Priority; Motif=$r.NumberPattern; Usages=($r.OnlinePstnUsages -join ' | '); SBC=($r.OnlinePstnGatewayList -join ' | ')}
})
$sections['Dépendances par SBC'] = @(foreach ($g in $gateways) {
    $fqdn = [string]$g.Identity
    $linked = @($routes | Where-Object { $_.OnlinePstnGatewayList -contains $fqdn })
    if (!$linked.Count) { Add-AuditReview $fqdn 'Aucune référence exacte dans les listes de SBC des routes collectées.' }
    foreach ($r in $linked) {
        if ($g.Enabled -eq $false) { Add-AuditReview $fqdn "SBC désactivé référencé par $($r.Identity)." }
        $names = @($r.OnlinePstnUsages | Where-Object { $_ })
        if (!$names.Count) { Add-AuditReview $r.Identity 'Aucun usage remonté pour cette route.' }
        foreach ($name in $names) {
            $matchesForUsage = @($policies | Where-Object { $_.OnlinePstnUsages -contains $name })
            if (!$matchesForUsage.Count) { Add-AuditReview $r.Identity "Usage $name absent des stratégies collectées." }
            [pscustomobject]@{SBC=$fqdn; Route=$r.Identity; Usage=$name; Stratégies=($matchesForUsage.Identity -join ' | ')}
        }
    }
})
foreach ($r in $routes) {
    foreach ($gw in $r.OnlinePstnGatewayList) {
        if ($gateways.Identity -notcontains $gw) { Add-AuditReview $r.Identity "Référence sans correspondance exacte dans les SBC collectés : $gw" }
    }
}
$html = @"
<!doctype html><html lang="fr"><meta charset="utf-8"><title>Audit Teams Phone</title>
<style>body{font:16px system-ui;color:#162f46;margin:4%;background:#f6fafb}section{overflow:auto}table{border-collapse:collapse;width:100%;background:white}th,td{text-align:left;padding:.6em;border-bottom:1px solid #d5e0e5;overflow-wrap:anywhere}th{background:#16445a;color:white}h2{color:#006960}small{color:#526774}</style>
<h1>Teams Phone · Inventaire</h1><p>Début de collecte $($start.ToString('yyyy-MM-dd HH:mm:ss zzz')) · Données confidentielles</p>
<p>Les rapprochements reposent sur les identifiants et noms renvoyés. Vérifier les résultats dans Teams avant toute modification. Aucun appel ni test de disponibilité effectué.</p>
"@
$all = [ordered]@{'Points à vérifier'=$reviews.ToArray()} + $sections
foreach ($key in $all.Keys) {
    $rows = $all[$key]
    $html += "<section><h2>$key <small>($($rows.Count))</small></h2>"
    if ($rows.Count) { $html += ($rows | ConvertTo-Html -Fragment) -join [Environment]::NewLine }
    else { $html += '<p>Aucune ligne.</p>' }
    $html += '</section>'
}
$path = Join-Path $OutputDirectory ("TeamsPhone-{0:yyyyMMdd-HHmmss}-{1}.html" -f $start,[guid]::NewGuid().ToString('N').Substring(0,8))
($html + '</html>') | Set-Content -LiteralPath $path -Encoding utf8
Get-Item -LiteralPath $path

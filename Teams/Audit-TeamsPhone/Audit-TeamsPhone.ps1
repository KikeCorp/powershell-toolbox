#requires -Version 7.2
<#
.SYNOPSIS
Creates a French, offline Teams Phone configuration report (1.0.0-rc.2).
.DESCRIPTION
Connect with Connect-MicrosoftTeams first. No tenant writes. Protect the report.
Requires read access to Teams users, numbers, voice apps, routing and policies.
.PARAMETER CallFlowsOnly
Skip policies, gateways and dial plans. Retain voice application dependencies.
.PARAMETER OutputDirectory
Existing protected folder. Defaults to the current file system directory.
.EXAMPLE
./Audit-TeamsPhone.ps1 -OutputDirectory C:\Reports
#>
[CmdletBinding()]
param([Alias('Dossier')][string]$OutputDirectory = '.', [switch]$CallFlowsOnly)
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
if (!$CallFlowsOnly) {
    $routes = @(Get-CsOnlineVoiceRoute)
    $policies = @(Get-CsOnlineVoiceRoutingPolicy)
    $gateways = @(Get-CsOnlinePSTNGateway | ForEach-Object {
        $name = if ($_.Fqdn) { $_.Fqdn } else { $_.Identity }
        if (!$name) { throw "SBC sans FQDN ni identité." }
        [pscustomobject]@{Identity=[string]$name; Enabled=$_.Enabled; SipSignalingPort=$_.SipSignalingPort}
    })
    $usage = @(Get-CsOnlinePstnUsage)
    $plans = @(Get-CsTenantDialPlan)
}
$resources = @(Get-CsOnlineUser -AccountType ResourceAccount -Properties UserPrincipalName)
$accounts = @{}
foreach ($item in $numbers) {
    if ($item.AssignedPstnTargetId) { $accounts[[string]$item.AssignedPstnTargetId] = $null }
}
$sections['Utilisateurs voix'] = @(Get-CsOnlineUser -AccountType User -Properties UserPrincipalName,EnterpriseVoiceEnabled,LineURI | ForEach-Object {
    $assigned = $accounts.ContainsKey([string]$_.Identity)
    if ($_.Identity) { $accounts[[string]$_.Identity] = $_.UserPrincipalName }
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
if (!$CallFlowsOnly) {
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
}
# Associate applications with both direct configuration IDs and resource IDs.
$apps = @{}
$links = @{}
$edges = @{}
$phones = @{}
$calendar = [Collections.Generic.List[object]]::new()
$agents = [Collections.Generic.List[object]]::new()
$cards = [Text.StringBuilder]::new()
function ConvertTo-SafeText($value) { [Net.WebUtility]::HtmlEncode([string]$value) }
foreach ($item in $numbers) {
    $id = [string]$item.AssignedPstnTargetId
    if ($id) {
        if (!$phones.ContainsKey($id)) { $phones[$id] = @() }
        $phones[$id] += $item.TelephoneNumber
    }
}
$index = 0
foreach ($app in ($aa + $cq)) {
    $index++
    $key = [string]$app.Identity
    $apps[$key] = [pscustomobject]@{Anchor="app$index"; Label="$(if ($index -le $aa.Count) {'AA'} else {'CQ'}) · $($app.Name)"}
    foreach ($alias in (@($key) + @($app.Id) + @($app.ApplicationInstances))) {
        if (!$alias) { continue }
        $id = [string]$alias
        if ($links.ContainsKey($id) -and $links[$id] -ne $key) {
            Add-AuditReview $app.Name "Identifiant partagé, destination ambiguë : $id"
            $links[$id] = ''
        } else { $links[$id] = $key }
    }
}

function Add-FlowEdge($source, $condition, $action, $target, $fallback) {
    $id = [string]$target.Id
    if (!$id) { $id = [string]$fallback }
    if (!$id -and ($target -is [string] -or $target -is [guid])) { $id = [string]$target }
    $kind = [string]$target.Type
    $dest = ConvertTo-SafeText ((@($action,$kind,$id) | Where-Object { $_ }) -join ' ')
    $next = $links[$id]
    if ($next -and $action -notmatch 'Voicemail') {
        $node = $apps[$next]
        $dest = "<a href='#$($node.Anchor)'>$(ConvertTo-SafeText $node.Label)</a> · $dest"
        $from = [string]$source.Identity
        if ($from -ne $next -and $edges["$next/$from"] -and !$edges["$from/$next"]) {
            Add-AuditReview $source.Name "Renvoi réciproque avec $($node.Label) dans la configuration. Vérifier les conditions et les règles désactivées."
        }
        $edges["$from/$next"] = $true
        if ($next -eq [string]$source.Identity) { Add-AuditReview $source.Name "Renvoi vers lui-même ($condition)." }
    } elseif ($id -and $accounts[$id]) {
        $dest += " · $(ConvertTo-SafeText $accounts[$id])"
    }
    if (!$id -and $action -match '^(Forward|TransferCallToTarget|TransferCallToOperator|SharedVoicemail|Voicemail)$') {
        Add-AuditReview $source.Name "Destination non remontée ($condition)."
    } elseif ($id -and !$next -and $kind -match 'ApplicationEndpoint|ConfigurationEndpoint|VoiceApp') {
        Add-AuditReview $source.Name "Application non résolue ($condition) : $id"
    }
    [void]$cards.Append("<div class='edge'><span>$(ConvertTo-SafeText $condition)</span><b>→</b><span>$dest</span></div>")
}

function Format-FlowSchedule($schedule) {
    $week = $schedule.WeeklyRecurrentSchedule
    if ($week) {
        $mode = if ($week.ComplementEnabled -eq $true) { 'Hors des plages' }
                elseif ($null -eq $week.ComplementEnabled) { 'Inversion non renseignée' } else { 'Pendant les plages' }
        $days = [ordered]@{Monday='Lun';Tuesday='Mar';Wednesday='Mer';Thursday='Jeu';Friday='Ven';Saturday='Sam';Sunday='Dim'}
        $parts = foreach ($day in $days.Keys) {
            foreach ($slot in $week."$($day)Hours") { "$($days[$day]) $($slot.Start)–$($slot.End)" }
        }
        $range = $week.RecurrenceRange
        if ($range) { $mode += " ($($range.Type) $($range.StartDateTime) – $($range.EndDateTime) $($range.NumberOfOccurrences))" }
        return "$mode · $($parts -join ' / ')"
    }
    $dates = foreach ($slot in $schedule.FixedSchedule.DateTimeRanges) {
        '{0:yyyy-MM-dd HH:mm} → {1:yyyy-MM-dd HH:mm}' -f $slot.Start,$slot.End
    }
    if ($dates) { return ($dates -join ' / ') }
    return 'Plages non remontées'
}

foreach ($app in ($aa + $cq)) {
    $node = $apps[[string]$app.Identity]
    [void]$cards.Append("<article id='$($node.Anchor)'><a class='back' href='#map'>Index ↑</a><h3>$(ConvertTo-SafeText $node.Label)</h3><small>$(ConvertTo-SafeText $app.Identity)</small>")
    foreach ($instance in $app.ApplicationInstances) {
        $id = [string]$instance
        $name = $accounts[$id]
        if (!$name) { Add-AuditReview $app.Name "Compte non résolu : $id"; $name = $id }
        $line = ($phones[$id] | Where-Object { $_ }) -join ', '
        if (!$line) { $line = 'Sans numéro remonté' }
        [void]$cards.Append("<p class='entry'>$(ConvertTo-SafeText "$line → $name")</p>")
    }
    if ($node.Label.StartsWith('AA')) {
        $schedules = @{}
        $flows = @{}
        foreach ($s in $app.Schedules) { $schedules[[string]$s.Id] = $s }
        foreach ($flow in $app.CallFlows) { $flows[[string]$flow.Id] = $flow }
        $paths = @([pscustomobject]@{Label='Par défaut';Flow=$app.DefaultCallFlow})
        foreach ($assoc in $app.CallHandlingAssociations) {
            $s = $schedules[[string]$assoc.ScheduleId]
            $flow = $flows[[string]$assoc.CallFlowId]
            $state = if ($assoc.Enabled -eq $false) { 'désactivé' } elseif ($assoc.Enabled -eq $true) { 'actif' } else { 'état inconnu' }
            $label = "$($assoc.Type) · $($s.Name) · $state"
            if (!$s -or !$flow) { Add-AuditReview $app.Name "Association incomplète : $($assoc.ScheduleId) → $($assoc.CallFlowId)" }
            $calendar.Add([pscustomobject]@{Standard=$app.Name;Fuseau=$app.TimeZoneId;Règle=$label;Priorité=$assoc.Priority;Plages=(Format-FlowSchedule $s);Flux=$flow.Name;Id=$assoc.CallFlowId})
            $paths += [pscustomobject]@{Label=$label;Flow=$flow}
        }
        foreach ($pathInfo in $paths) {
            $flow = $pathInfo.Flow
            if (!$flow.Menu.MenuOptions) { Add-FlowEdge $app $pathInfo.Label 'Aucune option remontée' $null $null }
            foreach ($opt in $flow.Menu.MenuOptions) {
                $target = if ($opt.Action -eq 'TransferCallToOperator') { $app.Operator } else { $opt.CallTarget }
                $label = "$($pathInfo.Label) · $($flow.Name) · $($opt.DtmfResponse) $($opt.VoiceResponses -join ', ')"
                Add-FlowEdge $app $label $opt.Action $target $null
            }
        }
    } else {
        $members = @{}
        foreach ($userId in $app.Users) { $members[[string]$userId] = 'Direct' }
        foreach ($agent in $app.Agents) {
            $id = [string]$agent.ObjectId
            if ($id) { $members[$id] = "$($members[$id]) Agent · OptIn=$($agent.OptIn)" }
        }
        foreach ($id in $members.Keys | Sort-Object) {
            $agents.Add([pscustomobject]@{File=$app.Name;FileId=$app.Identity;Membre=$accounts[$id];Id=$id;Source=$members[$id]})
        }
        foreach ($field in 'DistributionLists','ChannelId','ShiftsTeamId','ShiftsSchedulingGroupId') {
            foreach ($value in $app.$field) {
                if ($value) { $agents.Add([pscustomobject]@{File=$app.Name;FileId=$app.Identity;Membre='';Id=$value;Source=$field}) }
            }
        }
        if (!$members.Count) { Add-AuditReview $app.Name 'Aucun agent individuel remonté. Vérifier les groupes, le canal ou les plannings.' }
        if ($app.AgentsCapped -eq $true -or $app.AgentsInSyncWithDistributionLists -eq $false) { Add-AuditReview $app.Name 'Vérifier la limite ou la synchronisation des agents.' }
        [void]$cards.Append("<p>$($members.Count) agent(s) identifié(s) · $(ConvertTo-SafeText $app.RoutingMethod)</p>")
        $rules = [ordered]@{Overflow="Débordement · seuil $($app.OverflowThreshold)";Timeout="Attente · $($app.TimeoutThreshold) s";NoAgent="Sans agent · $($app.NoAgentApplyTo)"}
        foreach ($rule in $rules.Keys) {
            $action = $app."$($rule)Action"
            if ($action) { Add-FlowEdge $app $rules[$rule] $action $app."$($rule)ActionTarget" $app."$($rule)ActionTargetId" }
        }
    }
    [void]$cards.Append('</article>')
}
$sections['Horaires et jours fériés'] = $calendar.ToArray()
$sections['Agents et sources de membres'] = $agents.ToArray()
$nav = foreach ($node in $apps.Values | Sort-Object Label) { "<a href='#$($node.Anchor)'>$(ConvertTo-SafeText $node.Label)</a>" }

$html = @"
<!doctype html><html lang="fr"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Audit Teams Phone</title>
<style>body{font:16px system-ui;color:#162f46;margin:4%;background:#f6fafb}section{overflow:auto}table{border-collapse:collapse;width:100%;background:white}th,td{text-align:left;padding:.6em;border-bottom:1px solid #d5e0e5;overflow-wrap:anywhere}th{background:#16445a;color:white}h2{color:#006960}small{color:#526774}article{margin:1rem 0;padding:1.2rem;background:white;border-left:5px solid #19766e;border-radius:8px;break-inside:avoid}article:target{outline:3px solid #df8630}h3{margin:0 0 .4em}.back{float:right}a{color:#075677;font-weight:600}nav{display:flex;flex-wrap:wrap;gap:.8em}nav a,.entry{background:#d9f3ea;padding:.6em;border-radius:5px}.edge{display:grid;grid-template-columns: minmax(0,2fr) auto minmax(0,3fr);gap:.7em;align-items:center;margin:.45em 0}.edge span{padding:.75em;background:#eef4fa;border-radius:6px}.edge span:last-child{background:#f8f2e7}b{color:#13706d;font-size:1.5em}body{overflow-wrap:anywhere;max-width:1400px;margin:3% auto;padding:0 2%}th,td{min-width:6em}section{margin-top:1em}@media print{section{overflow:visible}table{font-size:8pt;table-layout:fixed}td,th{min-width:0}.back{display:none}}</style>
<h1>Teams Phone · $(if ($CallFlowsOnly) { "Parcours d’appels" } else { "Inventaire" })</h1><p>Début de collecte $($start.ToString('yyyy-MM-dd HH:mm:ss zzz')) · Données confidentielles</p>
<p>Les rapprochements reposent sur les identifiants et noms renvoyés. Vérifier les résultats dans Teams avant toute modification. Aucun appel ni test de disponibilité effectué.</p>
<nav><a href="#reviews">Points à vérifier</a><a href="#hours">Horaires et jours fériés</a><a href="#agents">Agents</a></nav>
<h2 id="map">Parcours d’appels</h2>
<p>Choisir une application puis suivre les destinations soulignées. Les règles désactivées sont conservées. Les horaires et les agents figurent sous la carte. AA = standard, CQ = file.</p>
<nav>$($nav -join ' ')</nav>
$($cards.ToString())
"@
$all = [ordered]@{'Points à vérifier'=$reviews.ToArray()} + $sections
foreach ($key in $all.Keys) {
    $rows = $all[$key]
    $sectionId = switch ($key) {
        'Points à vérifier' { 'reviews' }
        'Horaires et jours fériés' { 'hours' }
        'Agents et sources de membres' { 'agents' }
        default { 'table' + ($key -replace '[^a-zA-Z]','') }
    }
    $html += "<section id='$sectionId'><a class='back' href='#map'>Index ↑</a><h2>$key <small>($($rows.Count))</small></h2>"
    if ($rows.Count) { $html += ($rows | ConvertTo-Html -Fragment) -join [Environment]::NewLine }
    else { $html += '<p>Aucune ligne.</p>' }
    $html += '</section>'
}
$path = Join-Path $OutputDirectory ("TeamsPhone-{0:yyyyMMdd-HHmmss}-{1}.html" -f $start,[guid]::NewGuid().ToString('N').Substring(0,8))
($html + '</html>') | Set-Content -LiteralPath $path -Encoding utf8
Get-Item -LiteralPath $path

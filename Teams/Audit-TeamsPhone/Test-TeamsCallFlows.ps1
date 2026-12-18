#requires -Version 7.2
# Offline fixtures. Never contact Teams.
$ErrorActionPreference = 'Stop'
function Get-CsPhoneNumberAssignment {
    [pscustomobject]@{TelephoneNumber='+33 1 99 00 00 01';AssignedPstnTargetId='ra1'}
}
function Get-CsOnlineUser($AccountType) {
    if ($AccountType -eq 'User') {
        [pscustomobject]@{Identity='u';UserPrincipalName='alex@example.org'}
    } else {
        [pscustomobject]@{Identity='ra1';UserPrincipalName='accueil@example.org'}
        [pscustomobject]@{Identity='ra2';UserPrincipalName='support@example.org'}
    }
}
function Get-CsOnlineVoiceRoute { throw 'Unexpected policy inventory' }
function Get-CsAutoAttendant {
    $menu = @{MenuOptions=@(
        @{DtmfResponse='Tone1';Action='TransferCallToTarget';CallTarget=@{Id='ra2';Type='ApplicationEndpoint'}}
        @{DtmfResponse='Tone2';Action='TransferCallToTarget';CallTarget=@{Id='aa2';Type='ConfigurationEndpoint'}}
    )}
    $closed = @{Id='f1';Name='Fermeture';Menu=@{MenuOptions=@(@{Action='DisconnectCall'})}}
    $slot = @{Start='09:00';End='17:00'}
    [pscustomobject]@{
        Identity='aa1';Name='Accueil';ApplicationInstances=@('ra1');TimeZoneId='Romance Standard Time'
        DefaultCallFlow=@{Name='Accueil de jour';Menu=$menu};CallFlows=@($closed)
        Schedules=@(
            @{Id='s1';Name='Semaine';WeeklyRecurrentSchedule=@{ComplementEnabled=$true;MondayHours=@($slot);TuesdayHours=@($slot);WednesdayHours=@($slot);ThursdayHours=@($slot);FridayHours=@($slot)}}
            @{Id='s2';Name="Jour de l’an";FixedSchedule=@{DateTimeRanges=@(@{Start=[datetime]'2027-01-01';End=[datetime]'2027-01-02'})}}
        )
        CallHandlingAssociations=@(
            @{Type='AfterHours';ScheduleId='s1';CallFlowId='f1';Enabled=$true}
            @{Type='Holiday';ScheduleId='s2';CallFlowId='f1';Enabled=$true}
        )
    }
    [pscustomobject]@{Identity='aa2';Name='Astreinte';DefaultCallFlow=@{Name='Garde';Menu=@{MenuOptions=@(@{Action='TransferCallToOperator'})}};Operator=@{Id='u';Type='User'}}
}
function Get-CsCallQueue {
    [pscustomobject]@{
        Identity='cq1';Name='Support';ApplicationInstances=@('ra2');RoutingMethod='RoundRobin'
        Agents=@(@{ObjectId='u';OptIn=$false});Users=@('u');DistributionLists=@('g1')
        TimeoutThreshold=60;TimeoutAction='Forward';TimeoutActionTarget=@{Id='ra1';Type='ApplicationEndpoint'}
        OverflowThreshold=5;OverflowAction='Forward';OverflowActionTargetId='aa2'
        NoAgentAction='SharedVoicemail';NoAgentActionTarget='g1'
    }
}
$folder = New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString()))
try {
    $file = & "$PSScriptRoot/Audit-TeamsPhone.ps1" -OutputDirectory $folder.FullName -CallFlowsOnly
    $html = [Net.WebUtility]::HtmlDecode((Get-Content $file.FullName -Raw))
    foreach ($token in 'Hors des plages','Ven 09:00','2027-01-01','OptIn=False','alex@example.org','SharedVoicemail g1','60 s','→ accueil@example.org',"href='#app3'>CQ · Support</a> · Transfer","href='#app1'>AA · Accueil</a> · Forward","href='#app2'>AA · Astreinte</a> · Forward",'Renvoi réciproque') {
        if (!$html.Contains($token)) { throw "Missing $token" }
    }
    function Get-CsAutoAttendant {
        [pscustomobject]@{Identity='a';Name='<img>';CallHandlingAssociations=@(@{ScheduleId='missing';Enabled=$false})}
    }
    function Get-CsCallQueue {
        [pscustomobject]@{Identity='q';Name='Test';TimeoutAction='Forward';TimeoutActionTargetId='q';OverflowAction='Forward';NoAgentAction='Forward';NoAgentActionTarget=@{Type='ApplicationEndpoint';Id='missing'}}
    }
    $file = & "$PSScriptRoot/Audit-TeamsPhone.ps1" -OutputDirectory $folder.FullName -CallFlowsOnly
    $raw = Get-Content $file.FullName -Raw
    if ($raw.Contains('<img>')) { throw 'Unsafe markup' }
    foreach ($token in 'Association incomplète','désactivé','lui-même','Destination non remontée','Application non résolue','Aucun agent individuel') {
        if (![Net.WebUtility]::HtmlDecode($raw).Contains($token)) { throw "Missing $token" }
    }
    'OK'
} finally {
    Remove-Item -LiteralPath $folder.FullName -Recurse -Force
}

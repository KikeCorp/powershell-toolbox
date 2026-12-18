$ErrorActionPreference='Stop'
function Get-CsTeamsCallingPolicy { [pscustomobject]@{Identity='CallingTest'} }
function Get-CsTeamsEmergencyCallingPolicy {}
function Get-CsTeamsEmergencyCallRoutingPolicy { [pscustomobject]@{Identity='EmergencyTest'} }
function Get-CsPhoneNumberAssignment($Top,$Skip) { if($Skip -gt 1000){return}; foreach($i in $Skip..([math]::Min(1000,($Skip+$Top-1)))){[pscustomobject]@{TelephoneNumber="+$i";AssignedPstnTargetId="a"}} }
function Get-CsAutoAttendant($First,$Skip) { if(!$Skip){1..100|ForEach-Object{[pscustomobject]@{Name='<script>';Identity=$_;DefaultCallFlow=@{Menu=@{MenuOptions=@(@{DtmfResponse='Tone2';CallTarget=@{Id='SupportTest'}})}}}}} }
function Get-CsCallQueue($First,$Skip) { if(!$Skip){1..100|ForEach-Object{[pscustomobject]@{Name='q';Identity=$_}}}else{[pscustomobject]@{Name='suite';Identity=101}} }
function Get-CsOnlineVoiceRoute {[pscustomobject]@{Identity='r';OnlinePstnGatewayList=@('sbc1','sbc2');OnlinePstnUsages=@('u')}}
function Get-CsOnlineVoiceRoutingPolicy {[pscustomobject]@{Identity='strat1';OnlinePstnUsages=@('u')}}
function Get-CsOnlinePSTNGateway {[pscustomobject]@{Fqdn='sbc1';Enabled=$false}}
function Get-CsOnlinePstnUsage {}
function Get-CsTenantDialPlan {}
function Get-CsOnlineUser($AccountType,$Properties){if($AccountType -eq 'User'){[pscustomobject]@{Identity='a';UserPrincipalName='test@example.org'}}}
$folder = New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString()))
try {
$f = & "$PSScriptRoot/Audit-TeamsPhone.ps1" -OutputDirectory $folder.FullName
$s=Get-Content $f.FullName -Raw
foreach($v in 'Tone2','SupportTest','CallingTest','EmergencyTest','Numéros <small>(1001)','Standards <small>(100)','Files <small>(101)','test@example.org','&lt;script&gt;','sbc2','d&#233;sactiv&#233;','<td>u</td><td>strat1</td>'){if(!$s.Contains($v)){throw $v}}
function Get-CsPhoneNumberAssignment {}
function Get-CsCallQueue {}
function Get-CsAutoAttendant {}
function Get-CsOnlineVoiceRoute {}
function Get-CsOnlinePSTNGateway {}
$f=& "$PSScriptRoot/Audit-TeamsPhone.ps1" -OutputDirectory $folder.FullName
if(!(Select-String -Path $f.FullName -SimpleMatch 'Numéros <small>(0)')){throw 'empty'}
function Get-CsCallQueue {throw 'Access denied'}
try {& "$PSScriptRoot/Audit-TeamsPhone.ps1" -OutputDirectory $folder.FullName; throw 'expected failure'}catch{if($_.Exception.Message -ne 'Access denied'){throw}}
function Get-CsCallQueue { 1..100 | ForEach-Object { [pscustomobject]@{Identity=$_} } }
try { & "$PSScriptRoot/Audit-TeamsPhone.ps1" -OutputDirectory $folder.FullName; throw 'expected duplicate' }
catch { if ($_.Exception.Message -notlike '*duplicate*') { throw } }
if (@(Get-ChildItem -LiteralPath $folder.FullName).Count -ne 2) { throw 'unexpected output' }
'OK'
} finally {
    Remove-Item -LiteralPath $folder.FullName -Recurse -Force
}

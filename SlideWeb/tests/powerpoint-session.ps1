param([string]$Case)
$ErrorActionPreference='Stop'
$sessionIdForTest=[Diagnostics.Process]::GetCurrentProcess().SessionId
function New-TestProcess([string]$Name,[int]$Session,[bool]$Allowed) {
  $p=[pscustomobject]@{ProcessName=$Name;SessionId=$Session;HasExited=$false;Allowed=$Allowed}
  $p | Add-Member -MemberType ScriptMethod -Name Kill -Value {
      if (!$this.Allowed) {throw 'unexpected termination'}
      if ($Case -eq 'denied') {throw 'denied'}
      $this.HasExited=$true
  }
  return $p
}
$items=@(
  New-TestProcess 'WINWORD' $sessionIdForTest $false
  New-TestProcess 'POWERPNT' ($sessionIdForTest+1) $false
)
if ($Case -ne 'absent'){
    $items+=New-TestProcess 'POWERPNT' $sessionIdForTest $true
    $items+=New-TestProcess 'POWERPNT' $sessionIdForTest $true
}
function Get-Process { $items | Where-Object {!$_.HasExited} }
& "$PSScriptRoot\..\desktop\PowerPointSession.ps1" -ForceClose:($Case -ne 'probe')
$code=$LASTEXITCODE
$expected=@{absent=0;close=0;denied=20;probe=10}
if($code -ne $expected[$Case]){throw "$Case returned $code"}
if($Case -eq 'close' -and @($items | Where-Object HasExited).Count -ne 2){throw 'Did not close both instances'}
if($Case -ne 'close' -and @($items | Where-Object HasExited).Count){throw 'Unexpected close'}
Write-Output "PASS $Case"
exit 0

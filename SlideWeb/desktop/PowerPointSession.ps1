param([switch]$ForceClose)
# Exit codes: 0 closed, 10 running, 20 could not verify or close.
$ErrorActionPreference='Stop'
try {
    $session=[Diagnostics.Process]::GetCurrentProcess().SessionId
    function Get-SessionPowerPoint {
        Get-Process | Where-Object {
            $_.ProcessName -eq 'POWERPNT' -and $_.SessionId -eq $session
        }
    }
    $targets=@(Get-SessionPowerPoint)
    if (!$targets.Count) {exit 0}
    if (!$ForceClose) {exit 10}
    foreach($target in $targets) {
        try {
            if (!$target.HasExited) {$target.Kill()}
        } catch {
            if (!$target.HasExited) {throw}
        }
    }
    $timer=[Diagnostics.Stopwatch]::StartNew()
    do {
        if (!(Get-SessionPowerPoint)) {exit 0}
        Start-Sleep -Milliseconds 250
    } while ($timer.ElapsedMilliseconds -lt 10000)
    exit 20
} catch {exit 20}

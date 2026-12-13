param(
    [Parameter(Mandatory=$true)]
    [ValidatePattern('^[0-9a-fA-F]{40}$')]
    [string]$Thumbprint,
    [switch]$HeritageOnly
)
$ErrorActionPreference='Stop'
$stage=Join-Path $env:TEMP 'Panoburg-build_x'
$assembly=[reflection.assembly]::LoadFrom("$stage\Panoburg.dll")
$add=[Activator]::CreateInstance($assembly.GetType('Panoburg.Addin'))
[xml]$ribbon=$add.GetCustomUI('Microsoft.PowerPoint.Presentation')
$commands=$ribbon.SelectNodes('//*[local-name()="button"]')
if($commands.Count -ne 6){throw 'Unexpected ribbon'}
foreach ($c in $commands) {if(!(Test-Path "$stage\$($c.id).pptx")){throw $c.id}}
$hostType=$assembly.GetType('Panoburg.LocalHost')
$server=[Activator]::CreateInstance($hostType,$true)
$flags=[Reflection.BindingFlags]'Instance,NonPublic'
$cert=Get-Item -LiteralPath "Cert:\CurrentUser\My\$Thumbprint"
if (!$cert.HasPrivateKey -or $cert.Subject -ne 'CN=localhost' -or $cert.NotAfter -le (Get-Date)) {
    throw 'A valid localhost certificate with a private key is required.'
}
try {
    $types=[Type[]]@([Security.Cryptography.X509Certificates.X509Certificate2])
    $hostType.GetMethod('Start',$flags,$null,$types,$null).Invoke($server,@($cert.PSObject.BaseObject))
    curl.exe --fail --silent --show-error https://localhost:37423/ -o NUL
    if ($LASTEXITCODE) { throw 'TLS failed' }
    if ($HeritageOnly) { node tests\browser.cjs --heritage }
    else { node tests\browser.cjs }
    if($LASTEXITCODE){throw 'Offscreen tests failed'}
} finally {$server.Dispose();$cert.Dispose()}

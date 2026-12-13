param([switch]$Uninstall)
$ErrorActionPreference='Stop'
$file=Join-Path $PSScriptRoot 'thumbprint.txt'
$label='SlideWeb HTTPS (localhost)'
$labels=@($label,'Panoburg HTTPS (localhost)')
function Remove-PanoburgCertificate([string]$id) {
    if ($id -notmatch '^[A-Fa-f0-9]{40}$') {return}
    $leaf=Get-Item -LiteralPath "Cert:\CurrentUser\My\$id" -ErrorAction SilentlyContinue
    if (!$leaf -or $leaf.FriendlyName -notin $labels -or $leaf.Subject -ne 'CN=localhost') {return}
    $root="Cert:\CurrentUser\Root\$id"
    if (Test-Path -LiteralPath $root) {Remove-Item -LiteralPath $root -ErrorAction Stop}
    Remove-Item -LiteralPath "Cert:\CurrentUser\My\$id" -DeleteKey -ErrorAction Stop
}
try {
    if (Test-Path -LiteralPath $file) {
        $old=(Get-Content -LiteralPath $file -Raw).Trim()
        if ($Uninstall) {Remove-PanoburgCertificate $old; exit 0}
        if ($old -match '^[A-Fa-f0-9]{40}$') {
            $current=Get-Item -LiteralPath "Cert:\CurrentUser\My\$old" -ErrorAction SilentlyContinue
            if ($current.FriendlyName -in $labels -and $current.HasPrivateKey -and $current.NotAfter -gt (Get-Date).AddMonths(1) -and (Test-Path -LiteralPath "Cert:\CurrentUser\Root\$old")) {exit 0}
        }
    }
    if ($Uninstall) {exit 0}
    $leaf=New-SelfSignedCertificate -DnsName localhost -Type SSLServerAuthentication -FriendlyName $label -CertStoreLocation Cert:\CurrentUser\My -KeyExportPolicy NonExportable -NotAfter (Get-Date).AddYears(2) -KeyLength 2048 -HashAlgorithm SHA256 -TextExtension @('2.5.29.19={critical}{text}ca=false')
    try {
        $store=New-Object System.Security.Cryptography.X509Certificates.X509Store('Root','CurrentUser')
        $store.Open('ReadWrite')
        try {
            $publicOnly=[Security.Cryptography.X509Certificates.X509Certificate2]::new($leaf.RawData)
            $store.Add($publicOnly)
        } finally {$store.Close()}
        if (!(Test-Path -LiteralPath "Cert:\CurrentUser\Root\$($leaf.Thumbprint)")) {throw 'Certificate was not trusted'}
        Set-Content -LiteralPath $file -Value $leaf.Thumbprint -Encoding ASCII
    } catch {
        Remove-PanoburgCertificate $leaf.Thumbprint
        throw
    }
    if ($old) {Remove-PanoburgCertificate $old}
} catch {
    $_.Exception.Message | Out-File (Join-Path $PSScriptRoot 'setup-error.log') -Encoding utf8
    exit 1
}

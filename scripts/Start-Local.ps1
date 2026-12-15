# Windows only. Trust applies to the current Windows user and only for this HTTPS test.
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][switch]$TrustLocalCertificate
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if (-not $TrustLocalCertificate) { throw 'This command requires explicit trust for a temporary localhost certificate.' }
if (-not (Get-Command New-SelfSignedCertificate -ErrorAction SilentlyContinue)) {
    throw 'Windows certificate tools are required. On other platforms use local PEM files and npm start.'
}
$previousPfx = $env:LOCAL_PFX
$previousPassword = $env:LOCAL_PFX_PASSWORD
$certificate = $null
$path = $null
Push-Location (Split-Path -Parent $PSScriptRoot)
try {
    $npm = if (Get-Command npm.cmd -ErrorAction SilentlyContinue) { 'npm.cmd' } else { 'npm' }
    & $npm run build:dev
    if ($LASTEXITCODE -ne 0) { throw 'Development build failed. Run npm ci --ignore-scripts first.' }

    $certificate = New-SelfSignedCertificate -Type SSLServerAuthentication -DnsName localhost `
        -CertStoreLocation 'Cert:\CurrentUser\My' -KeyExportPolicy Exportable `
        -FriendlyName 'De Oever localhost development' -NotAfter (Get-Date).AddDays(1) `
        -TextExtension @('2.5.29.19={critical}{text}ca=false')
    $thumb = $certificate.Thumbprint
    $path = Join-Path (Join-Path $PWD 'certs') $thumb
    New-Item -ItemType Directory -Force -Path $path | Out-Null
    $env:LOCAL_PFX = Join-Path $path 'localhost.pfx'
    $env:LOCAL_PFX_PASSWORD = [guid]::NewGuid().ToString('N')
    $password = ConvertTo-SecureString -String $env:LOCAL_PFX_PASSWORD -AsPlainText -Force
    Export-PfxCertificate -Cert $certificate -FilePath $env:LOCAL_PFX -Password $password | Out-Null
    $public = Join-Path $path 'localhost.cer'
    Export-Certificate -Cert $certificate -FilePath $public | Out-Null
    Write-Host "Temporary localhost certificate thumbprint $thumb"
    Import-Certificate -FilePath $public -CertStoreLocation 'Cert:\CurrentUser\Root' | Out-Null

    & node scripts/serve.ts
    if ($LASTEXITCODE -ne 0) { throw 'Local HTTPS server failed.' }
}
finally {
    $env:LOCAL_PFX = $previousPfx
    $env:LOCAL_PFX_PASSWORD = $previousPassword
    if ($certificate) {
        foreach ($store in @('Root', 'My')) {
            $entry = "Cert:\CurrentUser\$store\$($certificate.Thumbprint)"
            if (Test-Path -LiteralPath $entry) { Remove-Item -LiteralPath $entry -ErrorAction Continue }
        }
    }
    if ($path -and (Test-Path -LiteralPath $path)) {
        Remove-Item -LiteralPath $path -Recurse -Force -ErrorAction Continue
    }
    Pop-Location
}

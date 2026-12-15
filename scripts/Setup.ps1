# Run from a clone of the source repository. These identifiers are public.
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][guid]$TenantId,
    [Parameter(Mandatory = $true)][guid]$ClientId,
    [string]$PublicBaseUrl = 'https://b1ts-admin.github.io/Outlook-Signature-De-Oever/',
    [switch]$VerifySite
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Push-Location (Split-Path -Parent $PSScriptRoot)
$before = @{}
foreach ($key in @('ENTRA_TENANT_ID', 'ENTRA_CLIENT_ID', 'PUBLIC_BASE_URL')) {
    $before[$key] = [Environment]::GetEnvironmentVariable($key, 'Process')
}

try {
    $npm = if (Get-Command npm.cmd -ErrorAction SilentlyContinue) { 'npm.cmd' } else { 'npm' }
    $env:ENTRA_TENANT_ID = $TenantId.ToString()
    $env:ENTRA_CLIENT_ID = $ClientId.ToString()
    $env:PUBLIC_BASE_URL = $PublicBaseUrl

    & $npm ci --ignore-scripts
    if ($LASTEXITCODE -ne 0) { throw 'Dependency installation failed.' }
    & $npm run check
    if ($LASTEXITCODE -ne 0) { throw 'Source checks failed.' }
    & $npm run build:release
    if ($LASTEXITCODE -ne 0) { throw 'Invalid release configuration or build failure.' }

    if ($VerifySite) {
        $siteArguments = @('scripts/verify-site.ts', $PublicBaseUrl)
        if (([uri]$PublicBaseUrl).AbsolutePath -ne '/') { $siteArguments += '--project' }
        & node @siteArguments
        if ($LASTEXITCODE -ne 0) { throw 'The public deployment does not match the local release.' }
    }
    Write-Host "Release manifest $((Resolve-Path 'dist/manifest.xml').Path)"
    Write-Host 'This command builds locally. It does not configure Entra, GitHub or Microsoft 365.'
}
finally {
    foreach ($key in $before.Keys) {
        [Environment]::SetEnvironmentVariable($key, $before[$key], 'Process')
    }
    Pop-Location
}

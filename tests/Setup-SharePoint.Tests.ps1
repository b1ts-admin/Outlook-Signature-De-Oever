#requires -Version 7.2
# Offline contract test. Local functions below replace all Microsoft.Graph calls.
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$setup = Join-Path $PSScriptRoot '../scripts/Setup-SharePoint.ps1'
$fixture = Get-Content -Raw (Join-Path $PSScriptRoot 'fixture-sharepoint.json') | ConvertFrom-Json -AsHashtable
$arguments = @{
    TenantId='11111111-1111-4111-8111-111111111111'
    AddinClientId='22222222-2222-4222-8222-222222222222'
    SetupClientId='33333333-3333-4333-8333-333333333333'
    SiteUrl='https://example.sharepoint.com/sites/Handtekeningen'
}
$state = @{
    sessions=0; closed=0; creates=0; grants=0; revokes=0; allLists=@{}; scopes=@()
    brokenPage=$false; badColumn=$false; badRole=$false; wrongTenant=$false
    signInFailure=''; attempts=0; browser=$false; browserAtLogin=$false; deviceAtLogin=$false
    optionWrites=0; graphCalls=0; restorationError=$false
}
$plan = & $setup -Mode Plan | ConvertFrom-Json -AsHashtable
if ($plan.Count -ne 3 -or ($plan.role -join ',') -ne 'write,read,read') { throw 'Incorrect plan.' }

function Get-MgGraphOption {
    [CmdletBinding()]
    param()
    @{DisableLoginByWAM=$state.browser}
}
function Set-MgGraphOption {
    [CmdletBinding()]
    param([bool]$DisableLoginByWAM)
    if ($state.restorationError -and !$DisableLoginByWAM) { throw 'Fixture restore failure.' }
    $state.optionWrites++
    $state.browser = $DisableLoginByWAM
}
function Connect-MgGraph {
    [CmdletBinding()]
    param($TenantId,$ClientId,$Scopes,$ContextScope,[switch]$NoWelcome,$Environment,[switch]$UseDeviceCode)
    if ($TenantId -ne $arguments.TenantId -or ($ClientId -and $ClientId -ne $arguments.SetupClientId) -or
        $ContextScope -ne 'Process' -or $Environment -ne 'Global' -or !$NoWelcome) {
        throw 'Incorrect administrator context.'
    }
    $state.attempts++
    $state.browserAtLogin=$state.browser
    $state.deviceAtLogin=[bool]$UseDeviceCode
    if ($state.signInFailure) {
        $inner = [System.Exception]::new($state.signInFailure + ' private-example@invalid.test token-placeholder')
        throw [System.Exception]::new('InteractiveBrowserCredential authentication failed:', $inner)
    }
    $state.sessions++
    $state.scopes += $Scopes
}
function Get-MgContext {
    $tid = if ($state.wrongTenant) { $arguments.AddinClientId } else { $arguments.TenantId }
    return @{AuthType='Delegated'; TenantId=$tid; ClientId=$arguments.SetupClientId}
}
function Disconnect-MgGraph {
    [CmdletBinding()]
    param()
    $state.closed++
}
function Invoke-MgGraphRequest {
    [CmdletBinding()]
    param($Method,$Uri,$OutputType,$Body,$ContentType)
    $state.graphCalls++
    if ($OutputType -ne 'Hashtable' -or $Uri.Contains('/items')) { throw 'Unexpected administrative request.' }
    $base = 'https://graph.microsoft.com/v1.0/sites/'
    $root = $base + $fixture.siteId + '/lists'
    if ($Method -eq 'GET' -and $Uri -eq ($base + 'example.sharepoint.com:/sites/Handtekeningen')) {
        return @{id=$fixture.siteId; webUrl=$arguments.SiteUrl}
    }
    if ($Method -eq 'GET' -and $Uri.StartsWith($root + '?')) {
        if ($state.brokenPage) { return @{value=@(); '@odata.nextLink'='https://outside.test'} }
        if ($Uri.EndsWith('?page=2')) { return @{value=@($state.allLists.Values)} }
        return @{value=@(); '@odata.nextLink'=($root + '?page=2')}
    }
    if ($Method -eq 'POST') {
        if (!$ContentType.StartsWith('application/json')) { throw 'Expected JSON.' }
        $json = ConvertFrom-Json -AsHashtable -InputObject $Body
        if ($Uri -eq $root) {
            $entry = @($plan | Where-Object { $_.name -eq $json.displayName })[0]
            $id = $fixture[$entry.key]
            if ($state.allLists.Contains($id) -or $json.list.template -ne 'genericList') { throw 'Unsafe list creation.' }
            $json.id = $id
            $json.columns += @{name='Title'; text=@{}}
            $json.permissions = @(@{id='other'; grantedToIdentitiesV2=@(@{application=@{id=$arguments.SetupClientId}}); roles=@('read')})
            $state.allLists[$id] = $json
            $state.creates++
            return $json
        }
    }
    if (!$Uri.StartsWith($root+'/')) { throw 'Unexpected Graph site.' }
    $resource = $Uri.Substring($root.Length+1).Split('/')
    $item = $state.allLists[$resource[0]]
    if (!$item) { throw 'Unknown list.' }
    if ($Method -eq 'GET' -and $resource[1] -eq 'columns') {
        if ($state.badColumn -and $item.id -eq $fixture.sharedListId) {
            return @{value=@($item.columns | Where-Object { $_.name -ne 'MailboxAddress' })}
        }
        return @{value=$item.columns}
    }
    if ($resource[1] -ne 'permissions') { throw 'Unexpected Graph endpoint.' }
    if ($Method -eq 'GET') {
        if ($state.badRole -and $item.id -eq $fixture.campaignListId) {
            return @{value=@(@{id='bad';grantedTo=@{application=@{id=$arguments.AddinClientId}};roles=@('write')})}
        }
        return @{value=$item.permissions}
    }
    if ($Method -eq 'POST') {
        if ($json.grantedToV2.application.id -ne $arguments.AddinClientId -or $json.roles.Count -ne 1) { throw 'Wrong permission target.' }
        $expected = if ($item.id -eq $fixture.personalListId) { 'write' } else { 'read' }
        if ($json.roles[0] -ne $expected) { throw 'Wrong role.' }
        $json.id = 'selected+id='
        $item.permissions += $json
        $state.grants++
        return $json
    }
    if ($Method -eq 'DELETE' -and $resource[2] -eq 'selected%2Bid%3D') {
        $item.permissions = @($item.permissions | Where-Object { $_.id -eq 'other' })
        $state.revokes++
        return
    }
    throw 'Unexpected list mutation.'
}

function Assert-SetupFails {
    param([scriptblock]$Action,[string]$Expected)
    try { & $Action } catch {
        if ($_.Exception.Message -match 'private-example|token-placeholder') { throw 'Authentication details escaped the error boundary.' }
        if ($_.Exception.Message -like "*$Expected*") { return }
        throw
    }
    throw "Expected setup failure matching $Expected."
}

Assert-SetupFails { & $setup @arguments -Mode Grant } 'Secure the three lists'
$bad = $arguments.Clone()
$bad.SetupClientId = $arguments.AddinClientId
Assert-SetupFails { & $setup @bad -Mode Create } 'isolated administrator'
$bad = $arguments.Clone()
$bad.AddinClientId = (Get-Content -Raw (Join-Path $PSScriptRoot '../config/settings.json') | ConvertFrom-Json).ADDIN_ID
Assert-SetupFails { & $setup @bad -Mode Create } 'XML manifest ID'
$bad = $arguments.Clone()
$bad.SiteUrl = 'https://example.sharepoint.com@outside.test/sites/Handtekeningen'
Assert-SetupFails { & $setup @bad -Mode Create } 'dedicated site'
$standard = $arguments.Clone()
$standard.Remove('SetupClientId')
Assert-SetupFails { & $setup @standard -Mode Create -SignIn Browser -WhatIf } 'requires a separate SetupClientId'
if ($state.attempts) { throw 'Preflight should be offline.' }

# The account picker can fail before displaying any UI. No automatic method change is allowed.
$state.signInFailure='No Windows prompt'
Assert-SetupFails { & $setup @arguments -Mode Create -WhatIf } '-SignIn Browser -WhatIf'
if ($state.attempts -ne 1 -or $state.optionWrites -or $state.deviceAtLogin -or $state.closed) {
    throw 'The default flow retried, changed the SDK option or disconnected an unrelated context.'
}
foreach ($test in @(
    @('AADSTS50011','desktop applications'),
    @('AADSTS50105','Assign the operator'),
    @('AADSTS65001','delegated Sites.Manage.All'),
    @('AADSTS53003','Conditional Access'),
    @('AADSTS700016','directory tenant ID'),
    @('AADSTS7000218','public client'),
    @('AADSTS123456','AADSTS123456')
)) {
    $state.signInFailure = $test[0]
    Assert-SetupFails { & $setup @arguments -Mode Create -SignIn Browser -WhatIf } $test[1]
    if ($state.browser -or !$state.browserAtLogin -or $state.deviceAtLogin) { throw 'Browser sign-in cleanup failed.' }
}
$state.signInFailure=''
$state.restorationError=$true
Assert-SetupFails { & $setup @arguments -Mode Create -SignIn Browser -WhatIf } 'Could not restore'
if ($state.graphCalls -or $state.sessions -ne $state.closed) { throw 'SharePoint was called after a sign-in or restore failure.' }
$state.restorationError=$false
$state.browser=$false
$changes = $state.optionWrites
& $setup @arguments -Mode Create -SignIn Browser -WhatIf
if (!$state.browserAtLogin -or $state.browser -or $state.optionWrites -ne ($changes+2)) { throw 'Browser preference not restored.' }
$state.browser=$true
$changes = $state.optionWrites
& $setup @arguments -Mode Create -SignIn Browser -WhatIf
if (!$state.browserAtLogin -or !$state.browser -or $state.optionWrites -ne $changes) { throw 'An existing browser preference was overwritten.' }
$state.browser=$false
& $setup @arguments -Mode Create -SignIn DeviceCode -WhatIf
if (!$state.deviceAtLogin -or $state.browserAtLogin -or $state.optionWrites -ne $changes) { throw 'Incorrect device code selection.' }
& $setup @standard -Mode Create -WhatIf
if ($state.deviceAtLogin -or $state.browserAtLogin -or $state.optionWrites -ne $changes) { throw 'Non-default sign-in leaked into the next call.' }
$state.wrongTenant = $true
Assert-SetupFails { & $setup @arguments -Mode Create } 'Unexpected administrator context'
$state.wrongTenant = $false
$state.brokenPage = $true
Assert-SetupFails { & $setup @arguments -Mode Create } 'pagination path'
$state.brokenPage = $false
& $setup @arguments -Mode Create -WhatIf
if ($state.creates) { throw 'WhatIf created a list.' }
& $setup @arguments -Mode Create
& $setup @arguments -Mode Create
if ($state.creates -ne 3 -or $state.grants) { throw 'Create must be idempotent and create no grants.' }
Assert-SetupFails { & $setup @arguments -Mode Verify } 'No grant'
$state.badColumn = $true
Assert-SetupFails { & $setup @arguments -Mode Grant -PermissionsReviewed } 'column name'
$state.badColumn = $false
$state.badRole = $true
Assert-SetupFails { & $setup @arguments -Mode Grant -PermissionsReviewed } 'Unexpected role'
$state.badRole = $false
& $setup @arguments -Mode Grant -PermissionsReviewed -WhatIf
if ($state.grants) { throw 'Failed preflight or WhatIf granted access.' }
& $setup @arguments -Mode Grant -PermissionsReviewed
& $setup @arguments -Mode Grant -PermissionsReviewed
if ($state.grants -ne 3) { throw 'Grants must be idempotent.' }
$result = & $setup @arguments -Mode Verify | ConvertFrom-Json -AsHashtable
if ($result.Count -ne 4) { throw 'Unexpected public setting.' }
foreach ($key in $fixture.Keys) { if ($result[$key] -ne $fixture[$key]) { throw "Incorrect $key." } }
& $setup @arguments -Mode Revoke -WhatIf
if ($state.revokes) { throw 'WhatIf revoked a grant.' }
& $setup @arguments -Mode Revoke -Confirm:$false
& $setup @arguments -Mode Revoke -Confirm:$false
if ($state.revokes -ne 3 -or $state.sessions -ne $state.closed -or $state.allLists.Count -ne 3) { throw 'Unsafe revocation or open session.' }
foreach ($item in $state.allLists.Values) {
    if ($item.permissions.Count -ne 1 -or $item.permissions[0].id -ne 'other') { throw 'Unrelated grant changed.' }
}
if (($state.scopes | Sort-Object -Unique) -join ',' -ne 'Sites.FullControl.All,Sites.Manage.All,Sites.Read.All') { throw 'Unexpected setup scope.' }
Write-Host 'Offline sign-in, privacy, preference restoration, SharePoint setup, verification and revoke tests passed.'

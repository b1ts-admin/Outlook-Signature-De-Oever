#requires -Version 7.2
<#
.SYNOPSIS
Creates the signature list schema, checks it, or manages the three selected-list grants.
.DESCRIPTION
Plan is offline. All other modes require Microsoft.Graph.Authentication and an interactive
administrator. The script never reads list items or changes human permissions. Follow
docs/SHAREPOINT.md to set item-level privacy and human permissions before Grant.
.PARAMETER SignIn
Default uses the Graph SDK's normal interactive flow. Browser selects the system
browser for a custom setup app and restores the SDK's previous WAM preference.
DeviceCode is an explicit choice only for organisations permitting that flow.
.EXAMPLE
.\Setup-SharePoint.ps1 @setup -Mode Create -SignIn Browser -WhatIf
#>
[CmdletBinding(SupportsShouldProcess=$true, ConfirmImpact='Medium')]
param(
    [ValidateSet('Plan','Create','Grant','Verify','Revoke')]
    [string]$Mode = 'Plan',
    [guid]$TenantId,
    [guid]$AddinClientId,
    [uri]$SiteUrl,
    [guid]$SetupClientId,
    [ValidateSet('Default','Browser','DeviceCode')]
    [string]$SignIn = 'Default',
    [switch]$PermissionsReviewed
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function New-SignatureColumn {
    param(
        [string]$Name,
        [ValidateSet('Key','Text','Long','Audience','Enabled','Priority')]
        [string]$Kind = 'Text',
        [int]$Length = 255,
        [string]$Description = ''
    )
    $column = @{ name=$Name; displayName=$Name; description=$Description }
    switch ($Kind) {
        'Key' {
            $column.text = @{ allowMultipleLines=$false; maxLength=$Length }
            $column.indexed = $true
            $column.enforceUniqueValues = $true
            $column.required = $true
        }
        'Text' { $column.text = @{ allowMultipleLines=$false; maxLength=$Length } }
        'Long' {
            $column.text = @{ allowMultipleLines=$true; linesForEditing=3; textType='plain'; appendChangesToExistingText=$false }
        }
        'Audience' {
            $column.choice = @{ choices=@('Intern','Extern','Beide'); allowTextEntry=$false; displayAs='dropDownMenu' }
            $column.defaultValue = @{ value='Intern' }
            $column.required = $true
        }
        'Enabled' {
            $column.boolean = @{}
            $column.defaultValue = @{ value='0' }
        }
        'Priority' {
            $column.number = @{ decimalPlaces='none'; minimum=0; maximum=999; displayAs='number' }
            $column.defaultValue = @{ value='0' }
        }
    }
    return $column
}

$definitions = @(
    @{
        name='Persoonlijke handtekeningen'
        key='personalListId'
        role='write'
        columns=@(
            New-SignatureColumn SignatureOwner Key 36 'Entra-object-id. Dit veld wordt automatisch ingevuld door de invoegtoepassing.'
            New-SignatureColumn Audience Audience -Description 'Voor welke ontvangers gelden de aanvullingen?'
            New-SignatureColumn WorkHours Text 120 'Werkuren in gewone tekst.'
            New-SignatureColumn AbsenceStart Text 16 'Begindatum en eventueel beginuur in Belgische tijd.'
            New-SignatureColumn AbsenceEnd Text 16 'Einddatum en eventueel einduur in Belgische tijd.'
            New-SignatureColumn AbsenceText Text 180 'Eigen afwezigheidsmelding.'
            New-SignatureColumn BookingUrl Long -Description 'HTTPS-link naar Microsoft Bookings.'
            New-SignatureColumn PersonalNote Text 180 'Korte mededeling in gewone tekst.'
        )
    }
    @{
        name='Gedeelde postvakken'
        key='sharedListId'
        role='read'
        columns=@(
            New-SignatureColumn MailboxAddress Key -Description 'Primair e-mailadres van het gedeelde postvak in kleine letters.'
            New-SignatureColumn Enabled Enabled -Description 'Deze contactgegevens gebruiken.'
            New-SignatureColumn JobTitle Text -Description 'Functie of teamnaam.'
            New-SignatureColumn OfficeLocation Long -Description 'Locaties in volgorde, gescheiden door |.'
            New-SignatureColumn StreetAddress Long -Description 'Straat en huisnummer per locatie, gescheiden door |.'
            New-SignatureColumn PostalCode Long -Description 'Postcodes per locatie, gescheiden door |.'
            New-SignatureColumn City Long -Description 'Gemeenten per locatie, gescheiden door |.'
            New-SignatureColumn BusinessPhones Long -Description 'Vaste nummers per locatie, gescheiden door |.'
            New-SignatureColumn MobilePhone Long -Description 'Mobiele nummers per locatie en eventuele contactpersonen, gescheiden door |.'
        )
    }
    @{
        name='Handtekeningcampagnes'
        key='campaignListId'
        role='read'
        columns=@(
            New-SignatureColumn Enabled Enabled -Description 'Campagne inschakelen binnen de opgegeven periode.'
            New-SignatureColumn StartDate Text 10 'Vanaf deze dag in België, in de vorm JJJJ-MM-DD. Leeg voor geen begindatum.'
            New-SignatureColumn EndDate Text 10 'Tot en met deze dag in België, in de vorm JJJJ-MM-DD. Leeg voor geen einddatum.'
            New-SignatureColumn Priority Priority -Description 'Het hoogste getal krijgt voorrang, van 0 tot 999.'
            New-SignatureColumn Audience Audience -Description 'Voor welke ontvangers geldt de campagne?'
            New-SignatureColumn Greeting Text 200 'Korte boodschap in gewone tekst.'
            New-SignatureColumn BannerUrl Long -Description 'Openbare HTTPS-link naar een goedgekeurde png- of jpg-afbeelding.'
            New-SignatureColumn BannerAlt Text 150 'Beschrijving van de afbeelding.'
            New-SignatureColumn LinkUrl Long -Description 'Goedgekeurde HTTPS-link voor de campagne.'
            New-SignatureColumn LinkLabel Text 80 'Tekst van de link.'
        )
    }
)

if ($Mode -eq 'Plan') {
    ConvertTo-Json -InputObject $definitions -Depth 12
    return
}

if (!$TenantId -or $TenantId -eq [guid]::Empty -or !$AddinClientId -or $AddinClientId -eq [guid]::Empty -or $TenantId -eq $AddinClientId) {
    throw 'Supply the directory tenant ID and the distinct Outlook application client ID.'
}
if ($SetupClientId -eq $AddinClientId -or $SetupClientId -eq $TenantId) {
    throw 'Use an isolated administrator client, never the Outlook application or tenant ID.'
}
$settingsFile = Join-Path $PSScriptRoot '../config/settings.json'
if (Test-Path -LiteralPath $settingsFile -PathType Leaf) {
    $manifestId = [guid](Get-Content -Raw -LiteralPath $settingsFile | ConvertFrom-Json).ADDIN_ID
    if ($AddinClientId -eq $manifestId -or $SetupClientId -eq $manifestId) {
        throw 'Use the Entra application client ID. The Outlook XML manifest ID cannot receive a Graph grant.'
    }
}
if (!$SiteUrl -or !$SiteUrl.IsAbsoluteUri -or
    $SiteUrl.OriginalString -notmatch '^https://[a-z0-9][a-z0-9-]*\.sharepoint\.com/(sites|teams)/[a-z0-9_-]+/?$') {
    throw 'Use a dedicated site URL such as https://example.sharepoint.com/sites/Handtekeningen.'
}
if ($Mode -eq 'Grant' -and !$PermissionsReviewed) {
    throw 'Secure the three lists, confirm the personal item-level settings and review the staff groups first. Then use -PermissionsReviewed.'
}
if (!(Get-Command Connect-MgGraph -ErrorAction SilentlyContinue)) {
    throw 'Install Microsoft.Graph.Authentication in PowerShell 7 before running this mode.'
}

$graph = 'https://graph.microsoft.com/v1.0'
function Invoke-SignatureGraph {
    param([string]$Method, [string]$Url, [hashtable]$Payload)
    if (!$Url.StartsWith("$graph/sites/", [StringComparison]::Ordinal)) {
        throw 'Invalid Graph path.'
    }
    $request = @{ Method=$Method; Uri=$Url; OutputType='Hashtable'; ErrorAction='Stop' }
    if ($null -ne $Payload) {
        $request.Body = ConvertTo-Json -InputObject $Payload -Depth 15 -Compress
        $request.ContentType = 'application/json; charset=utf-8'
    }
    Invoke-MgGraphRequest @request
}

function Get-SignatureCollection {
    param([string]$Url)
    $next = $Url
    $path = $Url.Split('?')[0]
    for ($page = 0; $page -lt 100; $page++) {
        $response = Invoke-SignatureGraph GET $next
        if ($null -eq $response -or !$response.Contains('value')) { throw 'Incomplete Graph collection.' }
        foreach ($entry in $response['value']) { $entry }
        $next = [string]$response['@odata.nextLink']
        if (!$next) { return }
        if (!$next.StartsWith($path + '?', [StringComparison]::Ordinal)) {
            throw 'Unexpected Graph pagination path. No access was granted from this response.'
        }
    }
    throw 'Too many pages of list metadata. Use a dedicated, private site.'
}

function Assert-SignatureColumns {
    param([hashtable]$Definition, [string]$ListUrl)
    $columns = @(Get-SignatureCollection "$ListUrl/columns")
    $title = @($columns | Where-Object { $_['name'] -ceq 'Title' })
    if ($title.Count -ne 1) { throw "Missing Title column on $($Definition.name)." }
    foreach ($wanted in $Definition.columns) {
        $matchesByName = @($columns | Where-Object { $_['name'] -ceq $wanted.name })
        $where = "$($Definition.name) / $($wanted.name)"
        if ($matchesByName.Count -ne 1) { throw "Missing or ambiguous internal column name on $where." }
        $column = $matchesByName[0]
        foreach ($type in @('text','boolean','choice','number')) {
            if ($wanted.Contains($type) -and $null -eq $column[$type]) { throw "Expected $type on $where." }
        }
        if ($wanted['required'] -and !$column['required']) { throw "Make $where required." }
        if ($wanted['enforceUniqueValues'] -and (!$column['indexed'] -or !$column['enforceUniqueValues'])) {
            throw "Enable indexing and unique values on $where."
        }
        if ($wanted.Contains('text')) {
            $actual = $column['text']
            if ([bool]$actual['allowMultipleLines'] -ne $wanted.text.allowMultipleLines) { throw "Incorrect text type on $where." }
            if ($wanted.text.allowMultipleLines -and
               ($actual['textType'] -ne 'plain' -or $actual['appendChangesToExistingText'])) {
                throw "Use plain text without appending changes on $where."
            }
            if (!$wanted.text.allowMultipleLines -and $actual['maxLength'] -and $actual['maxLength'] -lt $wanted.text.maxLength) {
                throw "The maximum length on $where is too short."
            }
        }
        if ($wanted.Contains('choice')) {
            $actual = $column['choice']
            if ($actual['allowTextEntry'] -or $actual['displayAs'] -eq 'checkBoxes' -or
                (($actual['choices'] | Sort-Object) -join ',') -cne 'Beide,Extern,Intern') {
                throw "Use a single choice of Intern, Extern or Beide on $where."
            }
        }
    }
}

function Get-SignatureAppGrant {
    param([string]$ListUrl)
    $grants = @(Get-SignatureCollection "$ListUrl/permissions")
    foreach ($grant in $grants) {
        $appIds = @(
            foreach ($key in @('grantedToV2','grantedTo','grantedToIdentitiesV2','grantedToIdentities')) {
                foreach ($principal in @($grant[$key])) {
                    if ($null -ne $principal -and $principal['application']) { [string]$principal['application']['id'] }
                }
            }
        )
        if ($appIds -contains $AddinClientId.ToString()) {
            if (@($appIds | Select-Object -Unique).Count -ne 1) { throw 'Ambiguous multi-application grant. Review it manually.' }
            $grant
        }
    }
}

function Get-SignatureSignInError {
    param([System.Management.Automation.ErrorRecord]$Failure)
    # Use known codes and fixed guidance only. The underlying SDK exception may
    # contain an account name, tenant information or an authentication challenge.
    $messages = @(
        if ($Failure.ErrorDetails) { $Failure.ErrorDetails.Message }
        $exception = $Failure.Exception
        for ($i = 0; $exception -and $i -lt 12; $i++) {
            $exception.Message
            $exception = $exception.InnerException
        }
    ) -join ' '
    $code = [regex]::Match($messages, '(?i)\bAADSTS[0-9]{4,10}\b').Value.ToUpperInvariant()
    $reason = if ($code) { " ($code)" } else { '' }
    $hint = switch -Regex ($code) {
        '^AADSTS(50011|500113)$' {
            'Check the setup app under Mobile and desktop applications. Register http://localhost for the browser and the Windows broker redirect with the setup client ID for WAM.'
            break
        }
        '^AADSTS(700016|50020|90002)$' {
            'Check the directory tenant ID, setup application client ID and administrator account in the same tenant.'
            break
        }
        '^AADSTS50105$' {
            'Assign the operator to the setup enterprise application under Users and groups.'
            break
        }
        '^AADSTS(65001|65004|90094)$' {
            "Check consent for the delegated $scope permission on the administrator client."
            break
        }
        '^AADSTS7000218$' {
            'Use a desktop public client for setup. Check its platform and allowed sign-in method. No client secret is needed.'
            break
        }
        '^AADSTS(53[0-9]+|50076|50079)$' {
            'Review the sign-in policy result and satisfy MFA and device requirements. Keep Conditional Access in force.'
            break
        }
        default {
            if ($messages -match 'Could not load file or assembly|Method not found|Could not load type') {
                'Start a clean pwsh -NoProfile session with an up-to-date Microsoft.Graph.Authentication module.'
            } elseif (!$code -and $SignIn -eq 'Default' -and $connect.ContainsKey('ClientId')) {
                'If no Windows prompt appeared, check the desktop redirects and retry with -SignIn Browser -WhatIf.'
            } elseif ($SignIn -eq 'Browser') {
                'Check the default browser, the http://localhost desktop redirect on the setup app and the installed Microsoft.Graph.Authentication version.'
            } elseif ($SignIn -eq 'DeviceCode') {
                'Confirm the setup client and organisation permit device code sign-in. Do not change tenant policy to bypass a block.'
            } else {
                'Check the administrator login, setup app configuration and Microsoft.Graph.Authentication module in a clean pwsh -NoProfile session.'
            }
        }
    }
    return "Graph administrator sign-in failed$reason. No SharePoint requests were made. $hint Review Entra ID > Monitoring & health > Sign-in logs. See docs/SHAREPOINT.md."
}

$scope = switch ($Mode) {
    'Create' { 'Sites.Manage.All' }
    'Verify' { 'Sites.Read.All' }
    default { 'Sites.FullControl.All' }
}
$connect = @{
    TenantId=$TenantId.ToString()
    Scopes=@($scope)
    ContextScope='Process'
    NoWelcome=$true
    Environment='Global'
}
if ($PSBoundParameters.ContainsKey('SetupClientId')) {
    if ($SetupClientId -eq [guid]::Empty) { throw 'Invalid administrator client ID.' }
    $connect.ClientId = $SetupClientId.ToString()
}
if ($SignIn -eq 'Browser') {
    if (!$connect.ContainsKey('ClientId')) {
        throw 'Browser sign-in requires a separate SetupClientId. The standard Graph PowerShell client always uses WAM on Windows.'
    }
    $optionCommand = Get-Command Set-MgGraphOption -ErrorAction SilentlyContinue
    if (!$optionCommand -or !$optionCommand.Parameters.ContainsKey('DisableLoginByWAM') -or
        !(Get-Command Get-MgGraphOption -ErrorAction SilentlyContinue)) {
        throw 'Browser selection requires a newer Microsoft.Graph.Authentication module. Update the module and reopen pwsh -NoProfile.'
    }
}
if ($SignIn -eq 'DeviceCode') {
    $connect.UseDeviceCode = $true
    Write-Host 'Use only the device code shown in this session. Never send the code to another person.'
}
Write-Host "Administrator sign-in ($SignIn). Delegated scope for $Mode is $scope."
$connected = $false
try {
    # This SDK option persists across PowerShell sessions. Change it only on
    # explicit request and restore it before making even a read-only site call.
    $restoreWam = $false
    try {
        if ($SignIn -eq 'Browser') {
            $original = (Get-MgGraphOption -ErrorAction Stop).DisableLoginByWAM
            if ($original -isnot [bool]) { throw 'Unable to read the current Graph PowerShell WAM preference.' }
            if (!$original) {
                $restoreWam = $true
                Set-MgGraphOption -DisableLoginByWAM $true -ErrorAction Stop | Out-Null
                if (!(Get-MgGraphOption -ErrorAction Stop).DisableLoginByWAM) {
                    throw 'Graph PowerShell could not select the system browser. Check the installed authentication module.'
                }
            }
        }
        try {
            Connect-MgGraph @connect -ErrorAction Stop | Out-Null
            $connected = $true
        } catch {
            throw (Get-SignatureSignInError $_)
        }
    } finally {
        if ($restoreWam) {
            try {
                Set-MgGraphOption -DisableLoginByWAM $original -ErrorAction Stop | Out-Null
                if ((Get-MgGraphOption -ErrorAction Stop).DisableLoginByWAM -ne $original) { throw 'Preference mismatch.' }
            } catch {
                throw 'Could not restore the Graph SDK preference. Run Set-MgGraphOption -DisableLoginByWAM $false in PowerShell. No SharePoint requests were made.'
            }
        }
    }
    $context = Get-MgContext
    if ($context.AuthType -ne 'Delegated' -or $context.TenantId -ne $TenantId.ToString() -or
        $context.ClientId -eq $AddinClientId.ToString() -or
        ($connect.Contains('ClientId') -and $context.ClientId -ne $connect.ClientId)) {
        throw 'Unexpected administrator context. Check the tenant and administrator application.'
    }
    $hostname = $SiteUrl.Host
    $sitePath = $SiteUrl.AbsolutePath.TrimEnd('/')
    $site = Invoke-SignatureGraph GET "$graph/sites/${hostname}:$sitePath"
    $siteId = [string]$site['id']
    $ids = $siteId.Split(',')
    if ($ids.Count -ne 3 -or $ids[0] -ne $hostname -or
        [guid]$ids[1] -eq [guid]::Empty -or [guid]$ids[2] -eq [guid]::Empty -or
        ([string]$site['webUrl']).TrimEnd('/') -ne $SiteUrl.AbsoluteUri.TrimEnd('/')) {
        throw 'The returned site identity does not match the requested SharePoint site.'
    }
    $listRoot = "$graph/sites/$siteId/lists"
    $lists = @(Get-SignatureCollection ($listRoot + '?$select=id,displayName,list,webUrl'))
    $config = [ordered]@{ siteId=$siteId }
    $targets = @(
        foreach ($definition in $definitions) {
            $name = $definition.name
            $found = @($lists | Where-Object { $_['displayName'] -eq $name })
            if ($found.Count -gt 1) { throw "More than one list matches $name." }
            if (!$found.Count) {
                if ($Mode -eq 'Revoke') { Write-Warning "List missing. Check separately for a renamed list called $name."; continue }
                if ($Mode -ne 'Create') { throw "Missing $name. Run Create first." }
                if (!$PSCmdlet.ShouldProcess($SiteUrl, "Create empty list $name")) { continue }
                $payload = @{displayName=$name; list=@{template='genericList'}; columns=$definition.columns}
                $list = Invoke-SignatureGraph POST $listRoot $payload
            } else {
                $list = $found[0]
                if ($list['list']['template'] -ne 'genericList') { throw "Expected a generic list for $name." }
            }
            $id = [guid]$list['id']
            if ($id -eq [guid]::Empty -or $config.Values -contains $id.ToString()) { throw "Bad list identity on $name." }
            $config[$definition.key] = $id.ToString()
            $url = "$listRoot/$id"
            if ($Mode -ne 'Revoke') { Assert-SignatureColumns $definition $url }
            Write-Host "$name ($id)"
            if ($Mode -eq 'Create') { continue }
            $existing = @(Get-SignatureAppGrant $url)
            if ($existing.Count -gt 1) { throw "More than one grant exists on $name. Review them manually." }
            $permission = $null
            if ($existing.Count) {
                $permission = $existing[0]
                $roles = @($permission['roles'])
                if ($Mode -ne 'Revoke' -and ($roles.Count -ne 1 -or $roles[0] -ne $definition.role)) {
                    throw "Unexpected role on $name. Review it before revoking and granting again."
                }
                Write-Host "  Existing role for the Outlook app is $($roles -join ', ')."
            } elseif ($Mode -eq 'Verify') {
                throw "No grant for this client on $name. Run Grant after securing the lists."
            }
            @{name=$name; role=$definition.role; url=$url; grant=$permission}
        }
    )
    if ($Mode -eq 'Create') {
        if ($WhatIfPreference) {
            Write-Host 'Sign-in and site read succeeded. Dry run complete. No lists were created. Repeat without -WhatIf to create missing lists.'
        } else {
            Write-Host 'No app permissions were granted. Secure the human and item-level permissions in SharePoint now.'
        }
        return
    }
    # Preflight all lists before the first grant. A subsequent run safely resumes partial work.
    foreach ($target in $targets) {
        $permission = $target.grant
        $url = $target.url + '/permissions'
        if ($Mode -eq 'Grant' -and !$permission) {
            $description = "Grant $($target.role) to Outlook application $AddinClientId"
            if ($PSCmdlet.ShouldProcess($target.name, $description)) {
                $payload = @{
                    roles=@($target.role)
                    grantedToV2=@{application=@{id=$AddinClientId.ToString(); displayName='De Oever Handtekeningen'}}
                }
                Invoke-SignatureGraph POST $url $payload | Out-Null
                Write-Host "Granted $($target.role) on $($target.name)."
            }
        }
        if ($Mode -eq 'Revoke' -and $permission) {
            $grantId = [string]$permission['id']
            if (!$grantId -or $grantId -in @('.','..')) { throw 'Missing or invalid permission ID.' }
            if ($PSCmdlet.ShouldProcess($target.name, "Revoke the list grant for $AddinClientId")) {
                Invoke-SignatureGraph DELETE ($url + '/' + [uri]::EscapeDataString($grantId)) | Out-Null
                Write-Host "Revoked the selected permission on $($target.name)."
            }
        }
    }
    if ($Mode -eq 'Grant') {
        Write-Host 'Review human access and item-level settings again, then run Verify.'
    }
    if ($Mode -eq 'Verify') {
        if ($targets.Count -ne 3 -or $config.Count -ne 4) { throw 'Incomplete configuration.' }
        Write-Host 'The schema and the three application roles match. This does not verify staff access or item-level privacy.'
        Write-Host 'After the human access checks, copy the following public JSON into SHAREPOINT_CONFIG.'
        ConvertTo-Json -InputObject $config -Compress
    }
} finally {
    if ($connected) { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null }
}

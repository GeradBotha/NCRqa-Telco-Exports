#Requires -Version 5.1
<#
.SYNOPSIS
  Fast NCR/ITP CSV export from SharePoint GuardiansPost lists.

.DESCRIPTION
  Replaces the slow Power Automate flow with bulk SharePoint reads and in-memory
  transform/dedup. Produces:
    - DWN_NCRDATA_D_{monthStart}_{timestamp}.csv
    - DWN_NCRDATA_QA_{monthStart}_{timestamp}.csv

  Requires: Install-Module PnP.PowerShell -Scope CurrentUser (PnP modes only)

.EXAMPLE
  .\Export-NcrReport.ps1
  .\Export-NcrReport.ps1 -ReportMonth '2026-05' -OutputPath 'c:\exports' -Validate
  .\Export-NcrReport.ps1 -ReportMonth '2026-05' -UseWebLogin
  .\Export-NcrReport.ps1 -ReportMonth '2026-05' -ClientId 'your-app-id' -Tenant 'downergroup.onmicrosoft.com'

  Default auth uses Microsoft Graph device login (no Entra app registration by you).
  IT may need one-time admin consent for "Microsoft Graph Command Line Tools" (Sites.Read.All).
#>
[CmdletBinding()]
param(
    [string]$ReportMonth,
    [string]$OutputPath = (Split-Path -Parent $MyInvocation.MyCommand.Path),
    [string]$SiteUrl = 'https://downergroup.sharepoint.com/sites/GuardiansPost',
    [string]$AuditListId = '342ed2a3-eb31-4741-b826-470cfffd129e',
    [string]$NcrListId = '3b324580-0183-4859-bd23-2376c1858a66',
    [string]$ClientId = $(if ($env:ENTRAID_APP_ID) { $env:ENTRAID_APP_ID } elseif ($env:ENTRA_CLIENT_ID) { $env:ENTRA_CLIENT_ID } else { '' }),
    [string]$Tenant = $(if ($env:TENANT_NAME) { $env:TENANT_NAME } else { 'downergroup.onmicrosoft.com' }),
    [string]$UserEmail = 'gerad.botha3@downer.co.nz',
    [switch]$Validate,
    [switch]$UseInteractiveLogin,
    [switch]$UseDeviceLogin,
    [switch]$UseWebLogin,
    [switch]$ForceReconnect,
    [switch]$ConnectOnly,
    [switch]$InvestigateNcrFields,
    [string[]]$InvestigateMonths = @('2026-05', '2026-06')
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

#region Configuration

$Script:ValidChecklistTypes = @(
    'Build Co-Location'
    'Build Fibre Subdivisions'
    'Build Services'
    'Build Services Layer 2 ISP'
    'Build Services L2D Access'
    'Build Services L2D Aggregation'
    'Build Services L2D Transport'
    'Build Services M18'
    'MDU ROW Build'
    'NGA Maintenance'
    'NGA Provisioning'
    'Target Audit MDU & ROWs'
    'Target Audit NGA Provisioning'
)

$Script:ExcludedQuestions = @{
    'Target Audit MDU & ROWs'       = @('110.098', '110.099')
    'NGA Maintenance'               = @('5.005', '5.006')
}

# Always answered in the field but omitted from SharePoint Results2 (inferred N/A)
$Script:InferredQuestions = @{
    'Target Audit NGA Provisioning' = @('110.051')
    'Build Services - Layer 2 ISP' = @('14.007')
}

# When a job has duplicate question rows, drop the copy from these auditors if another auditor exists.
$Script:DeprioritizedAuditors = @(
    'janniedewit',
    'dougpower',
    'waltermcindoe'
)

$Script:CsvColumns = @(
    'Service Company', 'Job Number', 'Question', 'Categorization of Task', 'Technician',
    'Comment', 'Days to close', 'Auditor', 'Root Cause', 'CSA', 'Audit Type',
    'Statement of Work', 'Severity Rating', 'Corrective Action'
)

$Script:GraphBuiltInClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e'
$Script:UseGraphApi = $false
$Script:GraphAccessToken = $null
$Script:GraphSiteId = $null

#endregion

#region Helpers

function Ensure-PnPModule {
    if ($PSVersionTable.PSVersion.Major -lt 7) {
        $compatible = Get-Module -ListAvailable -Name PnP.PowerShell |
            Where-Object { $_.Version -lt [version]'2.0' } |
            Sort-Object Version -Descending |
            Select-Object -First 1
        if (-not $compatible) {
            throw @"
PnP.PowerShell 1.x is required for Windows PowerShell 5.1. Install it with:

  Install-Module PnP.PowerShell -RequiredVersion 1.12.0 -Scope CurrentUser

(PnP.PowerShell 3.x requires PowerShell 7+)
"@
        }
        Import-Module PnP.PowerShell -MaximumVersion 1.99.999 -ErrorAction Stop
    } else {
        Import-Module PnP.PowerShell -ErrorAction Stop
    }
}

function Test-SiteUrlMatch {
    param([string]$ExistingUrl, [string]$TargetUrl)
    if ([string]::IsNullOrWhiteSpace($ExistingUrl) -or [string]::IsNullOrWhiteSpace($TargetUrl)) { return $false }
    $existingPath = ([Uri]$ExistingUrl).GetLeftPart([UriPartial]::Path).TrimEnd('/').ToLowerInvariant()
    $targetPath = ([Uri]$TargetUrl).GetLeftPart([UriPartial]::Path).TrimEnd('/').ToLowerInvariant()
    return $existingPath -eq $targetPath
}

function Connect-PnPWithWebLogin {
    param(
        [string]$Url,
        [string]$UserEmail,
        [switch]$ForceAuthentication
    )
    Write-Host "Opening SharePoint web login at: $Url"
    if ($UserEmail) {
        Write-Host "  Sign in as: $UserEmail"
    }
    $connectParams = @{
        Url         = $Url
        UseWebLogin = $true
        ErrorAction = 'Stop'
    }
    if ($ForceAuthentication) {
        $connectParams['ForceAuthentication'] = $true
    }
    Connect-PnPOnline @connectParams
}

function Connect-GuardiansPost {
    param(
        [string]$Url,
        [string]$ClientId,
        [string]$Tenant,
        [string]$UserEmail,
        [switch]$Interactive,
        [switch]$DeviceLogin,
        [switch]$WebLogin,
        [switch]$ForceReconnect
    )
    Ensure-PnPModule
    $loginUrl = $Url.TrimEnd('/')

    $existing = $null
    try { $existing = Get-PnPConnection -ErrorAction Stop } catch { $existing = $null }

    if (-not $ForceReconnect -and $existing -and (Test-SiteUrlMatch $existing.Url $loginUrl)) {
        Write-Host "Using existing SharePoint connection to $($existing.Url)"
        return
    }

    if ($existing) { Disconnect-PnPOnline -ErrorAction SilentlyContinue }
    try {
        if ($DeviceLogin) {
            if (-not $ClientId) {
                throw @"
-ClientId is required for device login. Register an app: .\Register-NcrExportApp.ps1
Then run:
  .\Export-NcrReport.ps1 -ReportMonth '2026-05' -UseDeviceLogin -Validate
"@
            }
            Write-Host "Device login: open https://microsoft.com/devicelogin and sign in as $UserEmail"
            Connect-PnPOnline -Url $loginUrl -ClientId $ClientId -Tenant $Tenant -DeviceLogin -ErrorAction Stop
        } elseif ($WebLogin) {
            Connect-PnPWithWebLogin -Url $loginUrl -UserEmail $UserEmail -ForceAuthentication:$ForceReconnect
        } else {
            if (-not $ClientId) {
                throw @"
-ClientId is required for interactive login.

UseWebLogin often shows a blank sign-in page in modern browsers. Register a one-time Entra app instead:

  .\Register-NcrExportApp.ps1
  .\Register-NcrExportApp.ps1 -ClientId '<your-app-id>'

Then run:
  .\Export-NcrReport.ps1 -ReportMonth '2026-05' -Validate
"@
            }
            Write-Host "Opening Microsoft sign-in (interactive browser)..."
            Write-Host "  Sign in as: $UserEmail"
            Write-Host "  Entra app:   $ClientId"
            Connect-PnPOnline -Url $loginUrl -ClientId $ClientId -Tenant $Tenant -Interactive -ForceAuthentication:$ForceReconnect -ErrorAction Stop
        }
    } catch {
        throw @"
SharePoint sign-in failed. Sign in as $UserEmail when the browser opens.

  Disconnect-PnPOnline
  Connect-PnPOnline -Url '$loginUrl' -ClientId '$ClientId' -Tenant '$Tenant' -Interactive -ForceAuthentication
  .\Export-NcrReport.ps1 -ReportMonth '2026-05' -Validate

Register an app if you have not yet: .\Register-NcrExportApp.ps1

Original error: $($_.Exception.Message)
"@
    }
}

function Escape-ODataString {
    param([string]$Text)
    if ($null -eq $Text) { return '' }
    $Text.Replace("'", "''")
}

function Connect-GraphForExport {
    param(
        [string]$SiteUrl,
        [string]$Tenant,
        [string]$UserEmail
    )
    $clientId = $Script:GraphBuiltInClientId
    $scope = 'https://graph.microsoft.com/Sites.Read.All offline_access openid profile'
    $deviceCodeUri = "https://login.microsoftonline.com/$Tenant/oauth2/v2.0/devicecode"
    $tokenUri = "https://login.microsoftonline.com/$Tenant/oauth2/v2.0/token"

    Write-Host "Microsoft Graph device login (no custom Entra app required)"
    Write-Host "  Uses Microsoft's built-in app: Microsoft Graph Command Line Tools"
    Write-Host "  Sign in as: $UserEmail"

    try {
        $deviceResponse = Invoke-RestMethod -Method Post -Uri $deviceCodeUri -Body @{
            client_id = $clientId
            scope     = $scope
        } -ContentType 'application/x-www-form-urlencoded' -ErrorAction Stop
    } catch {
        throw @"
Graph device login failed to start.

If your tenant blocks the default Graph PowerShell app, ask IT to grant admin consent for
"Microsoft Graph Command Line Tools" with delegated permission Sites.Read.All
(or register a dedicated app: .\Register-NcrExportApp.ps1).

Original error: $($_.Exception.Message)
"@
    }

    Write-Host ""
    Write-Host "  1. Open: $($deviceResponse.verification_uri)"
    Write-Host "  2. Enter code: $($deviceResponse.user_code)"
    Write-Host ""

    $deadline = (Get-Date).AddSeconds([int]$deviceResponse.expires_in)
    do {
        Start-Sleep -Seconds ([Math]::Max(5, [int]$deviceResponse.interval))
        try {
            $token = Invoke-RestMethod -Method Post -Uri $tokenUri -Body @{
                grant_type  = 'urn:ietf:params:oauth:grant-type:device_code'
                client_id   = $clientId
                device_code = $deviceResponse.device_code
            } -ContentType 'application/x-www-form-urlencoded' -ErrorAction Stop
            $Script:GraphAccessToken = $token.access_token
            break
        } catch {
            $detail = $_.ErrorDetails.Message
            if ($detail -match 'authorization_pending') { continue }
            if ($detail -match 'AADSTS65001|consent') {
                throw @"
Admin consent is required for Microsoft Graph Command Line Tools (Sites.Read.All).

Ask your Entra admin to grant consent once for the organization - you do not need permission
to register your own app. After consent, re-run this script.

Details: $detail
"@
            }
            throw "Graph sign-in failed: $detail"
        }
    } while ((Get-Date) -lt $deadline)

    if ([string]::IsNullOrWhiteSpace($Script:GraphAccessToken)) {
        throw 'Graph device login timed out before authentication completed.'
    }

    Initialize-GraphSiteContext -SiteUrl $SiteUrl
    $Script:UseGraphApi = $true
    Write-Host "Graph connected. Site id: $($Script:GraphSiteId)"
}

function Invoke-GraphRequest {
    param([string]$Url)
    if ([string]::IsNullOrWhiteSpace($Script:GraphAccessToken)) {
        throw 'Not connected to Microsoft Graph.'
    }
    $headers = @{ Authorization = "Bearer $($Script:GraphAccessToken)" }
    Invoke-RestMethod -Method Get -Uri $Url -Headers $headers -ErrorAction Stop
}

function Get-GraphPagedResults {
    param([string]$InitialUrl)
    $results = [System.Collections.Generic.List[object]]::new()
    $url = $InitialUrl
    while ($url) {
        $response = Invoke-GraphRequest -Url $url
        foreach ($item in (Ensure-Array $response.value)) {
            if ($null -ne $item) { $results.Add($item) | Out-Null }
        }
        $nextProp = $response.PSObject.Properties['@odata.nextLink']
        $url = if ($null -ne $nextProp) { [string]$nextProp.Value } else { $null }
        if ([string]::IsNullOrWhiteSpace($url)) { $url = $null }
    }
    return ,@($results.ToArray())
}

function Initialize-GraphSiteContext {
    param([string]$SiteUrl)
    $uri = [Uri]$SiteUrl.TrimEnd('/')
    $sitePath = "$($uri.Host):$($uri.AbsolutePath)"
    $encodedPath = [Uri]::EscapeDataString($sitePath)
    $site = Invoke-GraphRequest -Url "https://graph.microsoft.com/v1.0/sites/$encodedPath"
    $Script:GraphSiteId = [string]$site.id
    if ([string]::IsNullOrWhiteSpace($Script:GraphSiteId)) {
        throw "Could not resolve Graph site id for $SiteUrl"
    }
}

function Convert-GraphItemToPnPShape {
    param($GraphItem, [string[]]$Fields)
    $fieldValues = @{}
    $fieldsObj = $GraphItem.fields
    if ($null -ne $fieldsObj) {
        foreach ($prop in $fieldsObj.PSObject.Properties) {
            if ($prop.Name -match '^@') { continue }
            $fieldValues[$prop.Name] = $prop.Value
        }
    }
    foreach ($field in $Fields) {
        if (-not $fieldValues.ContainsKey($field) -and $null -ne $fieldsObj) {
            $prop = $fieldsObj.PSObject.Properties[$field]
            if ($null -ne $prop) { $fieldValues[$field] = $prop.Value }
        }
    }
    $itemId = $GraphItem.id
    if ($null -eq $itemId -and $fieldValues.ContainsKey('id')) { $itemId = $fieldValues['id'] }
    if ($GraphItem.createdDateTime -and -not $fieldValues.ContainsKey('Created')) {
        $fieldValues['Created'] = $GraphItem.createdDateTime
    }
    if ($GraphItem.lastModifiedDateTime -and -not $fieldValues.ContainsKey('Modified')) {
        $fieldValues['Modified'] = $GraphItem.lastModifiedDateTime
    }
    [pscustomobject]@{
        Id          = $itemId
        FieldValues = $fieldValues
    }
}

function Get-GraphListItemsPaged {
    param(
        [string]$ListId,
        [string[]]$Fields
    )
    $encodedSiteId = ($Script:GraphSiteId -replace ',', '%2C')
    $url = "https://graph.microsoft.com/v1.0/sites/$encodedSiteId/lists/$ListId/items?`$top=999&`$expand=fields"
    Write-Host "  Loading via Microsoft Graph REST..."
    $graphItems = Get-GraphPagedResults -InitialUrl $url
    $shaped = foreach ($item in $graphItems) {
        Convert-GraphItemToPnPShape -GraphItem $item -Fields $Fields
    }
    Write-Host "  Graph loaded $(Get-CollectionCount $shaped) items"
    return ,@($shaped)
}

function Get-FlatAuditIdList {
    param([array]$AuditIds)
    $flat = [System.Collections.Generic.List[string]]::new()
    foreach ($entry in @($AuditIds)) {
        if ($entry -is [System.Collections.IEnumerable] -and $entry -isnot [string]) {
            foreach ($inner in @($entry)) {
                $text = [string]$inner
                if (-not [string]::IsNullOrWhiteSpace($text)) { $flat.Add($text) | Out-Null }
            }
        } else {
            $text = [string]$entry
            if (-not [string]::IsNullOrWhiteSpace($text)) { $flat.Add($text) | Out-Null }
        }
    }
    return @($flat.ToArray())
}

function Get-GraphListItemsByAuditIds {
    param(
        [string]$ListId,
        [string[]]$AuditIds,
        [string[]]$Fields
    )
    $auditIdList = @(Get-FlatAuditIdList $AuditIds)
    if ((Get-CollectionCount $auditIdList) -eq 0) { return ,@() }

    $auditIdSet = @{}
    foreach ($id in $auditIdList) { $auditIdSet[[string]$id] = $true }

    Write-Host "  Loading NCR list for in-memory AuditID match ($(Get-CollectionCount $auditIdList) audit IDs)..."
    $allNcr = Get-GraphListItemsPaged -ListId $ListId -Fields $Fields
    $matched = [System.Collections.Generic.List[object]]::new()
    foreach ($item in (Ensure-Array $allNcr)) {
        if (-not (Test-IsPnPListItem $item)) { continue }
        $id = [string](Get-ItemField $item @('AuditID', 'AuditId'))
        if ($id -and $auditIdSet.ContainsKey($id)) {
            $matched.Add($item) | Out-Null
        }
    }

    Write-Host "  Retrieved $($matched.Count) NCR items total"
    return @($matched.ToArray())
}

function Test-ListReadProbe {
    param(
        [string]$ListId,
        [string[]]$Fields = @('Created', 'ChecklistType', 'AuditStatus')
    )
    if ($Script:UseGraphApi) {
        $selectFields = ($Fields -join ',')
        $encodedSiteId = ($Script:GraphSiteId -replace ',', '%2C')
        $url = "https://graph.microsoft.com/v1.0/sites/$encodedSiteId/lists/$ListId/items?`$top=5&`$expand=fields(`$select=$selectFields)"
        $response = Invoke-GraphRequest -Url $url
        $rows = Ensure-Array $response.value
        return ,@($rows | ForEach-Object { Convert-GraphItemToPnPShape -GraphItem $_ -Fields $Fields })
    }

    Ensure-PnPModule
    $probe = @(Get-PnPListItem -List $ListId -PageSize 5 -ErrorAction Stop)
    return ,@($probe)
}

function Get-PnPConnectionBaseUrl {
    (Get-PnPConnection -ErrorAction Stop).Url.TrimEnd('/')
}

function Invoke-PnPWebRestMethod {
    param(
        [Parameter(Mandatory = $true)][string]$RelativePath,
        [string]$Method = 'Get'
    )
    if (-not $RelativePath.StartsWith('/')) { $RelativePath = "/$RelativePath" }
    $fullUrl = (Get-PnPConnectionBaseUrl) + $RelativePath
    Invoke-PnPSPRestMethod -Method $Method -Url $fullUrl -ErrorAction Stop
}

function Test-SharePointItemReadAccess {
    param([string]$ListId)
    try {
        $probe = Get-PnPListItem -List $ListId -PageSize 1 -ErrorAction Stop | Select-Object -First 1
        if ($null -ne $probe) { return $true }
    } catch { }

    try {
        $relativePath = ('/_api/web/lists/getbyid(''{0}'')/items?$select=Id&$top=1' -f $ListId)
        $response = Invoke-PnPWebRestMethod -RelativePath $relativePath
        $valueProp = $response.PSObject.Properties['value']
        if ($null -eq $valueProp) { return $false }
        return ((Get-CollectionCount (Ensure-Array $valueProp.Value)) -gt 0)
    } catch {
        return $false
    }
}

function Get-ReportMonthRange {
    param([string]$MonthString)
    if ($MonthString) {
        $start = [datetime]::ParseExact("$MonthString-01", 'yyyy-MM-dd', $null)
    } else {
        $today = Get-Date
        $start = Get-Date -Year $today.Year -Month $today.Month -Day 1
        $start = $start.AddMonths(-1)
    }
    $endInclusive = $start.AddMonths(1).AddDays(-1)
    $endExclusive = $start.AddMonths(1)
    [pscustomobject]@{
        Start        = $start
        End          = $endInclusive
        EndExclusive = $endExclusive
        MonthStart   = $start.ToString('yyyyMMdd')
        MonthEnd     = $endInclusive.ToString('yyyyMMdd')
        MonthLabel   = $start.ToString('MMMM yyyy')
    }
}

function Map-StatementOfWork {
    param([string]$ChecklistType)
    switch ($ChecklistType) {
        'MDU ROW Build'                  { return 'Target Audit MDU & ROWs' }
        'Build Fibre Subdivisions'       { return 'Build Services - Fibre Subdivisions' }
        'Build Services Layer 2 ISP'     { return 'Build Services - Layer 2 ISP' }
        'Build Services L2D Access'      { return 'Build Services - L2D Access' }
        'Build Services L2D Aggregation' { return 'Build Services - L2D Aggregation' }
        'Build Services L2D Transport'   { return 'Build Services - L2D Transport' }
        'Build Services M18'             { return 'Build Services - M18s' }
        'Build Co-Location'              { return 'Co-location' }
        'NGA Provisioning'               { return 'Target Audit NGA Provisioning' }
        'Target Audit MDU & ROWs'        { return 'Target Audit MDU & ROWs' }
        'Target Audit NGA Provisioning'  { return 'Target Audit NGA Provisioning' }
        default                          { return $ChecklistType }
    }
}

function Ensure-Array {
    param($Value)
    if ($null -eq $Value) {
        return @()
    }
    if ($Value -is [System.Array]) {
        return $Value
    }
    if ($Value -is [System.Collections.IEnumerable] -and $Value -isnot [string] -and $Value -isnot [hashtable]) {
        return @($Value)
    }
    return @($Value)
}

function Unwrap-ListResult {
    param($Items)
    $arr = @(Ensure-Array $Items)
    while ($arr.Count -eq 1 -and $arr[0] -is [System.Array]) {
        $arr = @($arr[0])
    }
    return $arr
}

function Get-CollectionCount {
    param($Value)
    if ($null -eq $Value) { return 0 }
    if ($Value -is [System.Collections.ICollection]) { return $Value.Count }
    ($Value | Measure-Object).Count
}

function Test-IsPnPListItem {
    param($Item)
    if ($null -eq $Item) { return $false }
    if ($Item.PSObject.Properties['FieldValues']) { return $true }
    if (Get-RestItemId $Item) { return $true }
    return $false
}

function Get-RestItemId {
    param($Item)
    if ($null -eq $Item) { return $null }
    foreach ($name in @('Id', 'ID', 'id')) {
        $prop = $Item.PSObject.Properties[$name]
        if ($null -ne $prop -and $null -ne $prop.Value) { return $prop.Value }
    }
    return $null
}

function Convert-RestItemToPnPShape {
    param($RestItem, [string[]]$Fields)
    $fieldValues = @{}
    foreach ($field in $Fields) {
        if ($null -ne $RestItem.PSObject.Properties[$field]) {
            $value = $RestItem.$field
            if ($value -is [psobject] -and $null -ne $value.LookupValue) {
                $fieldValues[$field] = $value
            } elseif ($value -is [psobject] -and $null -ne $value.Title) {
                $fieldValues[$field] = [pscustomobject]@{ LookupValue = [string]$value.Title }
            } else {
                $fieldValues[$field] = $value
            }
        }
    }
    foreach ($prop in $RestItem.PSObject.Properties) {
        if ($prop.Name -notmatch '^@|^odata' -and -not $fieldValues.ContainsKey($prop.Name)) {
            $fieldValues[$prop.Name] = $prop.Value
        }
    }
    [pscustomobject]@{
        Id          = (Get-RestItemId $RestItem)
        FieldValues = $fieldValues
    }
}

function Get-ODataFilterForAudits {
    param([datetime]$Start, [datetime]$EndExclusive, [switch]$DateOnly, [switch]$UseDateTimeLiteral)
    $startD = $Start.ToString('yyyy-MM-dd')
    $endD = $EndExclusive.ToString('yyyy-MM-dd')
    if ($UseDateTimeLiteral) {
        $filters = @(
            "Created ge datetime'$startD" + "T00:00:00'"
            "Created lt datetime'$endD" + "T00:00:00'"
        )
    } else {
        # Exact shape used by the Power Automate Get items action
        $filters = @(
            "Created gt '$startD'"
            "Created lt '$endD'"
        )
    }
    if (-not $DateOnly) {
        $checklistFilter = ($Script:ValidChecklistTypes | ForEach-Object { "ChecklistType eq '$_'" }) -join ' or '
        $statusFilter = "(AuditStatus eq 'Completed' or AuditStatus eq 'Complete')"
        $filters += "($checklistFilter)"
        $filters += $statusFilter
    }
    return ($filters -join ' and ')
}

function Test-CreatedInReportRange {
    param($Created, [datetime]$Start, [datetime]$EndInclusive)
    if ($null -eq $Created) { return $false }
    $createdDate = ([datetime]$Created).ToUniversalTime().Date
    $startDate = $Start.Date
    $endDate = $EndInclusive.Date
    return ($createdDate -ge $startDate -and $createdDate -le $endDate)
}

function Get-RestNextPageUrl {
    param($Response)
    $nextProp = $Response.PSObject.Properties['@odata.nextLink']
    if ($null -eq $nextProp -or $null -eq $nextProp.Value) { return $null }
    $nextLink = [string]$nextProp.Value
    if ($nextLink -match '(/_api/.+)$') { return $Matches[1] }
    if ($nextLink -match '(_api/.+)$') { return '/' + $Matches[1] }
    return $nextLink
}

function Get-AllListItemsViaRest {
    param(
        [string]$ListId,
        [string[]]$SelectFields,
        [string[]]$ShapeFields,
        [string]$Filter
    )
    $safeSelect = @('Id', 'Created') + (Get-ODataSafeFields $SelectFields) | Select-Object -Unique
    $select = ($safeSelect -join ',')
    $relativeUrl = ('/_api/web/lists/getbyid(''{0}'')/items?$select={1}&$top=5000' -f $ListId, $select)
    if ($Filter) {
        $relativeUrl += '&$filter=' + [Uri]::EscapeDataString($Filter)
    }

    $results = [System.Collections.Generic.List[object]]::new()
    do {
        $response = Invoke-PnPWebRestMethod -RelativePath $relativeUrl
        $valueProp = $response.PSObject.Properties['value']
        $rows = if ($null -ne $valueProp) { Ensure-Array $valueProp.Value } else { @() }
        foreach ($row in $rows) {
            if (-not (Get-RestItemId $row)) { continue }
            $shapeFor = if ($ShapeFields) { $ShapeFields } else { $SelectFields }
            $results.Add((Convert-RestItemToPnPShape -RestItem $row -Fields $shapeFor)) | Out-Null
        }
        $relativeUrl = Get-RestNextPageUrl $response
    } while ($relativeUrl)

    return ,@($results.ToArray())
}

function Get-PnPListItemsPaged {
    param(
        [string]$ListId,
        [string[]]$Fields
    )
    if ($Script:UseGraphApi) {
        return Get-GraphListItemsPaged -ListId $ListId -Fields $Fields
    }

    $list = Get-PnPList -Identity $ListId -ErrorAction Stop
    Write-Host "  SharePoint list '$($list.Title)' reports $($list.ItemCount) total items"

    Write-Host "  Loading via Get-PnPListItem (CSOM paging)..."
    $loaded = [System.Collections.Generic.List[object]]::new()
    Get-PnPListItem -List $list -PageSize 2000 -ErrorAction Stop | ForEach-Object {
        if ($null -ne $_) { $loaded.Add($_) | Out-Null }
    }
    $csomCount = Get-CollectionCount $loaded
    Write-Host "  Get-PnPListItem loaded $csomCount items"
    if ($csomCount -gt 0) {
        return ,@($loaded.ToArray())
    }

    Write-Host "  CSOM returned 0; trying SharePoint REST..."
    $restItems = Get-AllListItemsViaRest -ListId $ListId -SelectFields $Fields -ShapeFields $Fields
    Write-Host "  REST loaded $(Get-CollectionCount $restItems) items"
    return $restItems
}

function Get-ODataSafeFields {
    param([string[]]$Fields)
    @($Fields | Where-Object {
        $_ -notin @('TechName', 'AuditorName', 'ContractorName') -and
        $_ -notmatch '_x0020_'
    })
}

function Get-ListItemsViaOData {
    param(
        [string]$ListId,
        [datetime]$Start,
        [datetime]$EndExclusive,
        [string[]]$Fields,
        [switch]$DateOnly,
        [switch]$UseDateTimeLiteral
    )
    $filter = Get-ODataFilterForAudits -Start $Start -EndExclusive $EndExclusive -DateOnly:$DateOnly -UseDateTimeLiteral:$UseDateTimeLiteral
    return Get-AllListItemsViaRest -ListId $ListId -SelectFields $Fields -ShapeFields $Fields -Filter $filter
}

function Expand-PnPListItemsById {
    param(
        [string]$ListId,
        [object[]]$Items,
        [string[]]$Fields
    )
    $ids = @($Items | ForEach-Object {
        $id = Get-RestItemId $_
        if (-not $id) { $id = Get-ItemField $_ @('Id', 'ID') }
        $id
    } | Where-Object { $_ } | Select-Object -Unique)

    if ((Get-CollectionCount $ids) -eq 0) { return ,@($Items) }

    $byId = @{}
    $batchSize = 100
    for ($i = 0; $i -lt $ids.Count; $i += $batchSize) {
        $batch = $ids[$i..([math]::Min($i + $batchSize - 1, $ids.Count - 1))]
        $values = ($batch | ForEach-Object { "<Value Type='Counter'>$_</Value>" }) -join ''
        $fetched = Invoke-PnPListItemQuery -ListId $ListId -WhereClause @"
<In>
  <FieldRef Name='ID' />
  <Values>$values</Values>
</In>
"@ -Fields $Fields
        foreach ($item in $fetched) {
            $id = Get-RestItemId $item
            if (-not $id) { $id = Get-ItemField $item @('Id', 'ID') }
            if ($id) { $byId[[string]$id] = $item }
        }
    }

    $ordered = foreach ($item in $Items) {
        $id = Get-RestItemId $item
        if (-not $id) { $id = Get-ItemField $item @('Id', 'ID') }
        if ($id -and $byId.ContainsKey([string]$id)) { $byId[[string]$id] } else { $item }
    }
    return ,@($ordered)
}

function Escape-CamlText {
    param([string]$Text)
    if ($null -eq $Text) { return '' }
    $dq = [char]34
    $Text.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;').Replace($dq, '&quot;')
}

function Get-ItemField {
    param($Item, [string[]]$Names)
    if (-not (Test-IsPnPListItem $Item)) { return $null }
    foreach ($name in $Names) {
        if ($Item.FieldValues -and $Item.FieldValues.ContainsKey($name) -and $null -ne $Item.FieldValues[$name]) {
            return $Item.FieldValues[$name]
        }
        $prop = $Item.PSObject.Properties[$name]
        if ($null -ne $prop -and $null -ne $prop.Value) { return $prop.Value }
    }
    return $null
}

function Get-LookupText {
    param($Value)
    if ($null -eq $Value) { return '' }
    if ($Value -is [string]) { return $Value }
    if ($Value.LookupValue) { return [string]$Value.LookupValue }
    if ($Value.Email) { return [string]$Value.Email }
    return [string]$Value
}

function Convert-AuditTypeForOutput {
    param([string]$AuditType)
    if ($AuditType -in @('Final', 'Inflight')) { return 'Field Audit' }
    if ([string]::IsNullOrWhiteSpace($AuditType)) { return 'Desktop Audit' }
    if ($AuditType -in @('Field Audit', 'Desktop Audit', 'None')) { return $AuditType }
    return 'Desktop Audit'
}

function Convert-CategorizationFromResults {
    param([string]$Raw)
    if ([string]::IsNullOrWhiteSpace($Raw)) { return '' }
    $val = $Raw.Trim()
    $val = $val -replace '^NA$', 'N/A'
    $val = $val -replace '^FFA$', 'C'
    return $val
}

function Convert-CategorizationFromNcr {
    param([string]$Raw)
    if ([string]::IsNullOrWhiteSpace($Raw)) { return '' }
    $val = $Raw
    $val = $val -replace 'Fail Rework', 'FR'
    $val = $val -replace 'Fail No Rework', 'FNR'
    $val = $val -replace 'Fail Fixed at Audit', 'C'
    return $val
}

function Get-DaysToClose {
    param($Created, $Modified, $NcrClosedDate)
    if ($null -eq $NcrClosedDate) { return '' }
    try {
        $c = [datetime]$Created
        $closed = [datetime]$NcrClosedDate
        return [math]::Floor(($closed - $c).TotalDays).ToString()
    } catch {
        return ''
    }
}

function Build-AuditContextByAuditId {
    param([array]$Audits)
    $map = @{}
    foreach ($audit in (Ensure-Array $Audits)) {
        $auditId = [string](Get-ItemField $audit @('AuditID'))
        if ([string]::IsNullOrWhiteSpace($auditId)) { continue }
        if ($map.ContainsKey($auditId)) { continue }
        $checklist = [string](Get-ItemField $audit @('ChecklistType'))
        $map[$auditId] = [pscustomobject]@{
            Technician = (Get-LookupText (Get-ItemField $audit @('TechName'))) +
                [string](Get-ItemField $audit @('ContractingCompany'))
            Auditor   = Get-LookupText (Get-ItemField $audit @('AuditorName'))
            JobNumber = [string](Get-ItemField $audit @('JobNumber'))
            Sow       = Map-StatementOfWork $checklist
            Csa       = Get-ItemField $audit @('CSA')
            AuditType = Get-ItemField $audit @('Audit_x0020_Type', 'Audit Type')
        }
    }
    return $map
}

function Get-NcrOutputFieldValues {
    param($Item)
    @{
        'Comment'           = [string](Get-ItemField $Item @('Comment'))
        'Days to close'     = Get-DaysToClose (Get-ItemField $Item @('Created')) $null (Get-ItemField $Item @('NCRClosedDate'))
        'Root Cause'        = [string](Get-ItemField $Item @('Cause', 'Root Cause'))
        'Corrective Action' = [string](Get-ItemField $Item @('CorrectiveAction', 'Corrective Action'))
    }
}

function Build-NcrFieldOverlayMap {
    param(
        [array]$NcrItems,
        [hashtable]$AuditContextById = @{}
    )
    $map = @{}
    foreach ($item in (Unwrap-ListResult $NcrItems)) {
        $jobNumber = [string](Get-ItemField $item @('jobNumber', 'JobNumber'))
        $question = [string](Get-ItemField $item @('Question'))
        if ([string]::IsNullOrWhiteSpace($question)) { continue }

        $auditId = [string](Get-ItemField $item @('AuditID', 'AuditId'))
        $ctx = if ($auditId -and $AuditContextById.ContainsKey($auditId)) { $AuditContextById[$auditId] } else { $null }
        if ([string]::IsNullOrWhiteSpace($jobNumber) -and $ctx) { $jobNumber = $ctx.JobNumber }

        $checklist = Get-ItemField $item @('Checklist', 'ChecklistType')
        $sow = Map-StatementOfWork $checklist
        if (Test-ExcludedQuestion -Sow $sow -Question $question) { continue }

        $auditor = Get-LookupText (Get-ItemField $item @('AuditorName'))
        if ([string]::IsNullOrWhiteSpace($auditor) -and $ctx) { $auditor = $ctx.Auditor }
        if ([string]::IsNullOrWhiteSpace($jobNumber) -or [string]::IsNullOrWhiteSpace($auditor)) { continue }

        $key = "$jobNumber-$question|$auditor"
        $map[$key] = Get-NcrOutputFieldValues -Item $item
    }
    return $map
}

function Apply-NcrFieldOverlay {
    param(
        [System.Collections.IList]$Rows,
        [hashtable]$OverlayMap
    )
    if ($OverlayMap.Count -eq 0) {
        return [pscustomobject]@{ RowsUpdated = 0; FieldsSet = 0 }
    }
    $rowsUpdated = 0
    $fieldsSet = 0
    foreach ($row in $Rows) {
        $key = "$(Get-OutputSearchKey $row)|$(Get-OutputRowValue $row 'Auditor')"
        if (-not $OverlayMap.ContainsKey($key)) { continue }
        $overlay = $OverlayMap[$key]
        $changed = $false
        foreach ($field in @('Comment', 'Days to close', 'Root Cause', 'Corrective Action')) {
            $value = [string]$overlay[$field]
            if ([string]::IsNullOrWhiteSpace($value)) { continue }
            if ((Get-OutputRowValue $row $field) -ne $value) {
                $row.$field = $value
                $fieldsSet++
                $changed = $true
            }
        }
        if ($changed) { $rowsUpdated++ }
    }
    return [pscustomobject]@{ RowsUpdated = $rowsUpdated; FieldsSet = $fieldsSet }
}

function Get-SeverityRating {
    param([string]$Severity)
    if ([string]::IsNullOrWhiteSpace($Severity)) { return 'None' }
    if ($Severity -like 'CAT *') { return $Severity }
    return "CAT $Severity"
}

function Test-ExcludedQuestion {
    param([string]$Sow, [string]$Question)
    if (-not $Script:ExcludedQuestions.ContainsKey($Sow)) { return $false }
    return $Question -in $Script:ExcludedQuestions[$Sow]
}

function Add-InferredQuestionRows {
    param(
        [System.Collections.IList]$Rows
    )
    if ((Get-CollectionCount $Rows) -eq 0) { return 0 }

    $added = [System.Collections.Generic.List[object]]::new()
    $groups = @($Rows | Group-Object { "{0}|{1}" -f [string]$_.'Job Number', [string]$_.'Statement of Work' })

    foreach ($group in $groups) {
        $parts = $group.Name -split '\|', 2
        $sow = if ((@($parts).Count) -gt 1) { $parts[1] } else { '' }
        if (-not $Script:InferredQuestions.ContainsKey($sow)) { continue }

        $existingQuestions = @{}
        foreach ($row in $group.Group) {
            $q = [string]$row.Question
            if ($q) { $existingQuestions[$q] = $true }
        }

        $template = @($group.Group | Where-Object {
            -not [string]::IsNullOrWhiteSpace([string]$_.Technician)
        } | Select-Object -First 1)
        if ((Get-CollectionCount $template) -eq 0) { continue }
        $t = $template[0]
        $jobNumber = [string]$t.'Job Number'
        if ([string]::IsNullOrWhiteSpace($jobNumber)) { continue }

        foreach ($question in $Script:InferredQuestions[$sow]) {
            if ($existingQuestions.ContainsKey($question)) { continue }
            $added.Add((New-OutputRow @{
                'Service Company'        = 'Downer'
                'Job Number'             = $jobNumber
                'Question'               = $question
                'Categorization of Task' = 'N/A'
                'Technician'             = $t.Technician
                'Comment'                = $t.Comment
                'Days to close'          = ''
                'Auditor'                = $t.Auditor
                'Root Cause'             = ''
                'CSA'                    = $t.CSA
                'Audit Type'             = $t.'Audit Type'
                'Statement of Work'      = $sow
                'Severity Rating'        = 'None'
                'Corrective Action'      = ''
            })) | Out-Null
        }
    }

    foreach ($row in $added) {
        $Rows.Add($row) | Out-Null
    }
    return $added.Count
}

function New-OutputRow {
    param([hashtable]$Props)
    $row = [ordered]@{}
    foreach ($col in $Script:CsvColumns) {
        $row[$col] = if ($Props.ContainsKey($col)) { $Props[$col] } else { '' }
    }
    [pscustomobject]$row
}

function Parse-Results2Rows {
    param(
        $AuditItem,
        [string]$JobNumber,
        [string]$Sow,
        [string]$Technician,
        [string]$Comment,
        [string]$Auditor,
        [string]$Csa,
        [string]$AuditType
    )
    $results = Get-ItemField $AuditItem @('Results2', 'Results')
    if ([string]::IsNullOrWhiteSpace($results)) { return @() }

    $rows = @()
    foreach ($part in ($results -split ',')) {
        $part = $part.Trim()
        if (-not $part) { continue }

        $segments = $part -split ':', 2
        $question = $segments[0].Trim()
        if ([string]::IsNullOrWhiteSpace($question)) { continue }
        $category = if ((@($segments).Count) -gt 1) { Convert-CategorizationFromResults $segments[1].Trim() } else { '' }

        if (Test-ExcludedQuestion -Sow $Sow -Question $question) { continue }

        $rows += New-OutputRow @{
            'Service Company'        = 'Downer'
            'Job Number'             = $JobNumber
            'Question'               = $question
            'Categorization of Task' = $category
            'Technician'             = $Technician
            'Comment'                = $Comment
            'Days to close'          = ''
            'Auditor'                = $Auditor
            'Root Cause'             = ''
            'CSA'                    = $Csa
            'Audit Type'             = (Convert-AuditTypeForOutput $AuditType)
            'Statement of Work'      = $Sow
            'Severity Rating'        = 'None'
            'Corrective Action'      = ''
        }
    }
    return $rows
}

function Convert-NcrItemToRow {
    param(
        $Item,
        [hashtable]$AuditContextById = @{}
    )
    $jobNumber = [string](Get-ItemField $Item @('jobNumber', 'JobNumber'))
    $question = Get-ItemField $Item @('Question')
    if ([string]::IsNullOrWhiteSpace([string]$question)) { return $null }

    $auditId = [string](Get-ItemField $Item @('AuditID', 'AuditId'))
    $ctx = if ($auditId -and $AuditContextById.ContainsKey($auditId)) { $AuditContextById[$auditId] } else { $null }
    if ([string]::IsNullOrWhiteSpace($jobNumber) -and $ctx) { $jobNumber = $ctx.JobNumber }

    $checklist = Get-ItemField $Item @('Checklist', 'ChecklistType')
    $sow = Map-StatementOfWork $checklist
    if ([string]::IsNullOrWhiteSpace($sow) -and $ctx) { $sow = $ctx.Sow }
    if (Test-ExcludedQuestion -Sow $sow -Question $question) { return $null }

    $technician = (Get-LookupText (Get-ItemField $Item @('TechName'))) +
        (Get-ItemField $Item @('ContractorName', 'ContractingCompany'))
    if ([string]::IsNullOrWhiteSpace($technician) -and $ctx) { $technician = $ctx.Technician }

    $auditor = Get-LookupText (Get-ItemField $Item @('AuditorName'))
    if ([string]::IsNullOrWhiteSpace($auditor) -and $ctx) { $auditor = $ctx.Auditor }

    $auditType = Get-ItemField $Item @('Audit_x0020_Type', 'Audit Type')
    if ([string]::IsNullOrWhiteSpace([string]$auditType) -and $ctx) { $auditType = $ctx.AuditType }

    $csa = Get-ItemField $Item @('CSA')
    if ([string]::IsNullOrWhiteSpace([string]$csa) -and $ctx) { $csa = $ctx.Csa }

    $ncrFields = Get-NcrOutputFieldValues -Item $Item

    New-OutputRow @{
        'Service Company'        = 'Downer'
        'Job Number'             = $jobNumber
        'Question'               = $question
        'Categorization of Task' = (Convert-CategorizationFromNcr (Get-ItemField $Item @('Categorisation', 'Categorization')))
        'Technician'             = $technician
        'Comment'                = $ncrFields['Comment']
        'Days to close'          = $ncrFields['Days to close']
        'Auditor'                = $auditor
        'Root Cause'             = $ncrFields['Root Cause']
        'CSA'                    = $csa
        'Audit Type'             = (Convert-AuditTypeForOutput $(if ($auditType) { $auditType } else { 'Field Audit' }))
        'Statement of Work'      = $sow
        'Severity Rating'        = (Get-SeverityRating (Get-ItemField $Item @('Severity', 'Severity Rating')))
        'Corrective Action'      = $ncrFields['Corrective Action']
    }
}

function Get-CamlDateFilter {
    param([datetime]$Start, [datetime]$EndExclusive)
    # Match Power Automate OData: Created gt start and Created lt first day of next month
    $startIso = $Start.ToString('yyyy-MM-dd') + 'T00:00:00Z'
    $endIso = $EndExclusive.ToString('yyyy-MM-dd') + 'T00:00:00Z'
    @"
<And>
  <Geq><FieldRef Name='Created' /><Value IncludeTimeValue='TRUE' Type='DateTime'>$startIso</Value></Geq>
  <Lt><FieldRef Name='Created' /><Value IncludeTimeValue='TRUE' Type='DateTime'>$endIso</Value></Lt>
</And>
"@
}

function New-CamlOrChain {
    param([string]$FieldName, [string[]]$Values)
    if ((Get-CollectionCount $Values) -eq 0) { return '' }
    if ((Get-CollectionCount $Values) -eq 1) {
        return "<Eq><FieldRef Name='$FieldName' /><Value Type='Text'>$(Escape-CamlText $Values[0])</Value></Eq>"
    }
    $head = $Values[0]
    $tail = New-CamlOrChain -FieldName $FieldName -Values ($Values[1..($Values.Count - 1)])
    return "<Or><Eq><FieldRef Name='$FieldName' /><Value Type='Text'>$(Escape-CamlText $head)</Value></Eq>$tail</Or>"
}

function Get-CamlAuditFilter {
    param([datetime]$Start, [datetime]$EndExclusive)
    $dateFilter = Get-CamlDateFilter -Start $Start -EndExclusive $EndExclusive
    $checklistFilter = New-CamlOrChain -FieldName 'ChecklistType' -Values $Script:ValidChecklistTypes
    $statusFilter = New-CamlOrChain -FieldName 'AuditStatus' -Values @('Completed', 'Complete')
    @"
<And>
  $dateFilter
  $checklistFilter
  $statusFilter
</And>
"@
}

function Invoke-PnPListItemQuery {
    param(
        [string]$ListId,
        [string]$WhereClause,
        [string[]]$Fields
    )
    $fieldRefs = ($Fields | ForEach-Object { "<FieldRef Name='$_' />" }) -join ''
    $caml = @"
<View>
  <ViewFields>$fieldRefs</ViewFields>
  <Query><Where>$WhereClause</Where></Query>
</View>
"@
    $raw = Get-PnPListItem -List $ListId -Query $caml -PageSize 2000 -ErrorAction Stop
    $items = @()
    foreach ($item in (Ensure-Array $raw)) {
        if (Test-IsPnPListItem $item) { $items += $item }
    }
    return ,$items
}

function Get-ListItemsInRange {
    param(
        [string]$ListId,
        [datetime]$Start,
        [datetime]$End,
        [string[]]$Fields
    )
    Write-Host "  Querying list $ListId ..."
    Write-Host "  Created from $($Start.ToString('yyyy-MM-dd')) through $($End.ToString('yyyy-MM-dd')) (inclusive, UTC calendar dates)"

    Write-Host "  Loading list items and filtering Created in memory..."
    $allLoaded = Get-PnPListItemsPaged -ListId $ListId -Fields $Fields
    $matched = [System.Collections.Generic.List[object]]::new()
    foreach ($item in $allLoaded) {
        if (Test-CreatedInReportRange -Created (Get-ItemField $item @('Created')) -Start $Start -End $End) {
            $matched.Add($item) | Out-Null
        }
    }
    Write-Host "  In-memory date filter matched $(Get-CollectionCount $matched) of $(Get-CollectionCount $allLoaded) loaded items"
    $items = @($matched.ToArray())

    if ((Get-CollectionCount $allLoaded) -eq 0) {
        $listTitle = if ($Script:UseGraphApi) { $ListId } else { (Get-PnPList -Identity $ListId).Title }
        throw @"
Could not load any items from list '$listTitle'.

You signed in but the API returned zero rows. Try:

  .\Test-NcrSharePoint.ps1

If using Graph, confirm IT has consented Sites.Read.All for Microsoft Graph Command Line Tools.
"@
    }

    if ((Get-CollectionCount $items) -gt 0 -and -not $Script:UseGraphApi) {
        $missingResults = @($items | Where-Object { -not (Get-ItemField $_ @('Results2', 'Results')) })
        if ((Get-CollectionCount $missingResults) -gt 0) {
            Write-Host "  Loading additional fields for $(Get-CollectionCount $missingResults) items..."
            $items = Expand-PnPListItemsById -ListId $ListId -Items $items -Fields $Fields
        }
    }

    Write-Host "  Retrieved $(Get-CollectionCount $items) items"
    return ,$items
}

function Get-ListItemsByAuditIds {
    param(
        [string]$ListId,
        [string[]]$AuditIds,
        [string[]]$Fields
    )
    if ($Script:UseGraphApi) {
        return Get-GraphListItemsByAuditIds -ListId $ListId -AuditIds $AuditIds -Fields $Fields
    }

    if ((Get-CollectionCount $AuditIds) -eq 0) { return ,@() }

    $all = [System.Collections.Generic.List[object]]::new()
    $batchSize = 40
    $auditIdList = @(Get-FlatAuditIdList $AuditIds)

    if ((Get-CollectionCount $auditIdList) -eq 0) { return ,@() }

    for ($i = 0; $i -lt $auditIdList.Count; $i += $batchSize) {
        $batch = $auditIdList[$i..([math]::Min($i + $batchSize - 1, $auditIdList.Count - 1))]
        $values = ($batch | ForEach-Object { "<Value Type='Text'>$(Escape-CamlText $_)</Value>" }) -join ''
        Write-Host "  NCR batch $([int]($i / $batchSize) + 1) ($(Get-CollectionCount $batch) audit IDs)..."
        $items = Invoke-PnPListItemQuery -ListId $ListId -WhereClause @"
<In>
  <FieldRef Name='AuditID' />
  <Values>$values</Values>
</In>
"@ -Fields $Fields
        foreach ($item in $items) { if (Test-IsPnPListItem $item) { $all.Add($item) | Out-Null } }
    }

    Write-Host "  Retrieved $($all.Count) NCR items total"
    return @($all.ToArray())
}

function Get-NormalizedAuditorName {
    param([string]$Auditor)
    if ([string]::IsNullOrWhiteSpace($Auditor)) { return '' }
    return ($Auditor -replace '\s+', '').ToLowerInvariant()
}

function Test-DeprioritizedAuditor {
    param([string]$Auditor)
    $normalized = Get-NormalizedAuditorName $Auditor
    if (-not $normalized) { return $false }
    return $normalized -in $Script:DeprioritizedAuditors
}

function Remove-DeprioritizedAuditorDuplicates {
    param(
        [System.Collections.IList]$Rows,
        [System.Collections.IList]$QaIssues
    )
    if ((Get-CollectionCount $Rows) -eq 0) { return 0 }

    $inflatedJobKeys = @{}
    foreach ($jobGroup in @($Rows | Group-Object {
            "{0}|{1}" -f (Get-OutputRowValue $_ 'Job Number'), (Get-OutputRowValue $_ 'Statement of Work')
        })) {
        $uniqueQuestions = @($jobGroup.Group |
            ForEach-Object { Get-OutputRowValue $_ 'Question' } |
            Where-Object { -not [string]::IsNullOrWhiteSpace($_) } |
            Select-Object -Unique)
        if ($jobGroup.Count -gt (Get-CollectionCount $uniqueQuestions)) {
            $inflatedJobKeys[$jobGroup.Name] = $true
        }
    }
    if ($inflatedJobKeys.Count -eq 0) { return 0 }

    $rowsToRemove = [System.Collections.Generic.List[object]]::new()
    foreach ($jobGroup in @($Rows | Group-Object {
            "{0}|{1}" -f (Get-OutputRowValue $_ 'Job Number'), (Get-OutputRowValue $_ 'Statement of Work')
        })) {
        if (-not $inflatedJobKeys.ContainsKey($jobGroup.Name)) { continue }

        foreach ($searchKeyGroup in @($jobGroup.Group | Group-Object { Get-OutputSearchKey $_ })) {
            if ($searchKeyGroup.Count -le 1) { continue }

            $deprioritizedRows = @($searchKeyGroup.Group | Where-Object {
                Test-DeprioritizedAuditor (Get-OutputRowValue $_ 'Auditor')
            })
            if ((Get-CollectionCount $deprioritizedRows) -eq 0) { continue }

            $otherRows = @($searchKeyGroup.Group | Where-Object {
                -not (Test-DeprioritizedAuditor (Get-OutputRowValue $_ 'Auditor'))
            })
            if ((Get-CollectionCount $otherRows) -eq 0) { continue }

            foreach ($row in $deprioritizedRows) {
                $rowsToRemove.Add($row) | Out-Null
                $QaIssues.Add([pscustomobject]@{
                    'Issue Type'        = 'Duplicate question - deprioritized auditor removed'
                    'Job Number'        = (Get-OutputRowValue $row 'Job Number')
                    'Question'          = (Get-OutputRowValue $row 'Question')
                    'Search Key'        = (Get-OutputSearchKey $row)
                    'Auditor'           = (Get-OutputRowValue $row 'Auditor')
                    'Statement of Work' = (Get-OutputRowValue $row 'Statement of Work')
                    'Details'           = 'Removed duplicate question row for deprioritized auditor (Jannie De Wit / Doug Power / Walter McIndoe)'
                }) | Out-Null
            }
        }
    }

    if ($rowsToRemove.Count -eq 0) { return 0 }

    $removeRefs = @($rowsToRemove.ToArray())
    $kept = [System.Collections.Generic.List[object]]::new()
    foreach ($row in $Rows) {
        if ($removeRefs -contains $row) { continue }
        $kept.Add($row) | Out-Null
    }
    $Rows.Clear()
    foreach ($row in $kept) {
        $Rows.Add($row) | Out-Null
    }
    return $rowsToRemove.Count
}

function Get-OutputRowValue {
    param(
        $Row,
        [string]$Name
    )
    if ($null -eq $Row) { return '' }
    $prop = $Row.PSObject.Properties[$Name]
    if ($null -eq $prop) { return '' }
    return [string]$prop.Value
}

function Get-OutputSearchKey {
    param($Row)
    $searchKey = Get-OutputRowValue $Row 'Search Key'
    if (-not [string]::IsNullOrWhiteSpace($searchKey)) { return $searchKey }
    $job = Get-OutputRowValue $Row 'Job Number'
    $question = Get-OutputRowValue $Row 'Question'
    if ([string]::IsNullOrWhiteSpace($job) -or [string]::IsNullOrWhiteSpace($question)) { return '' }
    return "$job-$question"
}

function Test-ValidOutputRow {
    param($Row)
    if ($null -eq $Row) { return $false }
    $job = Get-OutputRowValue $Row 'Job Number'
    $question = Get-OutputRowValue $Row 'Question'
    $searchKey = Get-OutputSearchKey $Row
    $technician = Get-OutputRowValue $Row 'Technician'
    if ([string]::IsNullOrWhiteSpace($job)) { return $false }
    if ([string]::IsNullOrWhiteSpace($question)) { return $false }
    if ([string]::IsNullOrWhiteSpace($searchKey)) { return $false }
    if ($searchKey.Trim() -eq '-') { return $false }
    if ([string]::IsNullOrWhiteSpace($technician)) { return $false }
    return $true
}

function Get-InvalidOutputRowReason {
    param($Row)
    if ($null -eq $Row) { return 'Null row' }
    $job = Get-OutputRowValue $Row 'Job Number'
    $question = Get-OutputRowValue $Row 'Question'
    $searchKey = Get-OutputSearchKey $Row
    $technician = Get-OutputRowValue $Row 'Technician'
    if ([string]::IsNullOrWhiteSpace($job)) { return 'Empty Job Number' }
    if ([string]::IsNullOrWhiteSpace($question)) { return 'Empty Question' }
    if ([string]::IsNullOrWhiteSpace($searchKey) -or $searchKey.Trim() -eq '-') { return 'Empty Search Key' }
    if ([string]::IsNullOrWhiteSpace($technician)) { return 'Empty Technician' }
    return $null
}

function Merge-AndDedupeRows {
    param(
        [array]$NcrRows,
        [array]$AuditRows
    )
    $deduped = [System.Collections.Generic.List[object]]::new()
    $qaIssues = [System.Collections.Generic.List[object]]::new()
    $seen = @{}
    $skippedInvalid = 0

    foreach ($row in (@($NcrRows) + @($AuditRows))) {
        if (-not (Test-ValidOutputRow $row)) {
            $skippedInvalid++
            $qaIssues.Add([pscustomobject]@{
                'Issue Type'        = 'Invalid row'
                'Job Number'        = (Get-OutputRowValue $row 'Job Number')
                'Question'          = (Get-OutputRowValue $row 'Question')
                'Search Key'        = (Get-OutputSearchKey $row)
                'Auditor'           = (Get-OutputRowValue $row 'Auditor')
                'Statement of Work' = (Get-OutputRowValue $row 'Statement of Work')
                'Details'           = "Skipped row: $(Get-InvalidOutputRowReason $row)"
            }) | Out-Null
            continue
        }
        $key = "$(Get-OutputSearchKey $row)|$(Get-OutputRowValue $row 'Auditor')"
        if ($seen.ContainsKey($key)) {
            $qaIssues.Add([pscustomobject]@{
                'Issue Type'        = 'Duplicate SearchKey+Auditor'
                'Job Number'        = (Get-OutputRowValue $row 'Job Number')
                'Question'          = (Get-OutputRowValue $row 'Question')
                'Search Key'        = (Get-OutputSearchKey $row)
                'Auditor'           = (Get-OutputRowValue $row 'Auditor')
                'Statement of Work' = (Get-OutputRowValue $row 'Statement of Work')
                'Details'           = 'Skipped duplicate row - verify if legitimate re-test or multi-QA audit'
            }) | Out-Null
            continue
        }
        $seen[$key] = $true
        $deduped.Add($row) | Out-Null
    }

    return [pscustomobject]@{
        Rows           = $deduped
        QaIssues       = $qaIssues
        SkippedInvalid = $skippedInvalid
    }
}

function Export-NcrCsv {
    param(
        [array]$Rows,
        [string]$Path
    )
    $Rows | Select-Object $Script:CsvColumns | Export-Csv -Path $Path -NoTypeInformation -Encoding UTF8
}

function Get-FieldPopulationCount {
    param(
        [array]$Items,
        [string[]]$FieldNames
    )
    $count = 0
    foreach ($item in (Ensure-Array $Items)) {
        $value = Get-ItemField $item $FieldNames
        if (-not [string]::IsNullOrWhiteSpace([string]$value)) { $count++ }
    }
    return $count
}

function Show-RelevantSharePointFieldKeys {
    param($Item, [string]$Label)
    if (-not (Test-IsPnPListItem $Item)) { return }
    $keys = @($Item.FieldValues.Keys | Where-Object { $_ -match 'Audit|Comment|Cause|Correct|Close|Severity|NCR|Job' } | Sort-Object)
    Write-Host "  $Label relevant SharePoint fields:"
    if ((Get-CollectionCount $keys) -eq 0) {
        Write-Host '    (none matched filter)'
    } else {
        $keys | ForEach-Object { Write-Host "    $_" }
    }
}

function Invoke-NcrFieldInvestigation {
    param(
        [string[]]$Months,
        [string]$AuditListId,
        [string]$NcrListId,
        [string[]]$AuditFields,
        [string[]]$NcrFields
    )

    Write-Host "Loading full NCR list (read-only)..."
    $ncrAll = Get-PnPListItemsPaged -ListId $NcrListId -Fields $NcrFields
    Write-Host "  NCR list items loaded: $(Get-CollectionCount $ncrAll)"
    if ((Get-CollectionCount $ncrAll) -gt 0) {
        Show-RelevantSharePointFieldKeys $ncrAll[0] 'NCR list sample'
    }
    Write-Host "  NCR list totals (all loaded items):"
    Write-Host "    Comment:           $(Get-FieldPopulationCount $ncrAll @('Comment'))"
    Write-Host "    Cause:             $(Get-FieldPopulationCount $ncrAll @('Cause'))"
    Write-Host "    CorrectiveAction:  $(Get-FieldPopulationCount $ncrAll @('CorrectiveAction', 'Corrective Action'))"
    Write-Host "    NCRClosedDate:     $(Get-FieldPopulationCount $ncrAll @('NCRClosedDate', 'NCR Closed Date'))"

    foreach ($monthString in $Months) {
        $range = Get-ReportMonthRange -MonthString $monthString
        Write-Host ""
        Write-Host "========================================"
        Write-Host "  $($range.MonthLabel)"
        Write-Host "========================================"

        $allAudits = Get-ListItemsInRange -ListId $AuditListId -Start $range.Start -End $range.End -Fields $AuditFields
        $audits = @($allAudits | Where-Object {
            Test-IsPnPListItem $_
        } | Where-Object {
            $status = Get-ItemField $_ @('AuditStatus')
            $checklist = Get-ItemField $_ @('ChecklistType')
            $status -in @('Completed', 'Complete') -and $checklist -in $Script:ValidChecklistTypes
        })

        $ncrInMonth = @($(Ensure-Array $ncrAll) | Where-Object {
            Test-CreatedInReportRange -Created (Get-ItemField $_ @('Created')) -Start $range.Start -End $range.End
        })

        Write-Host "  Completed audits in month: $(Get-CollectionCount $audits)"
        Write-Host "  NCR items Created in month: $(Get-CollectionCount $ncrInMonth)"

        $withAuditId = @($audits | Where-Object { Get-ItemField $_ @('AuditID', 'AuditId') })
        Write-Host "  Audits with AuditID: $(Get-CollectionCount $withAuditId) / $(Get-CollectionCount $audits)"
        Write-Host "  Audit Comment populated: $(Get-FieldPopulationCount $audits @('Comment'))"

        if ((Get-CollectionCount $withAuditId) -gt 0) {
            $sample = $withAuditId[0]
            Write-Host "  Sample AuditID: $(Get-ItemField $sample @('AuditID','AuditId'))"
            Write-Host "  Sample audit Comment: '$(Get-ItemField $sample @('Comment'))'"
        } elseif ((Get-CollectionCount $audits) -gt 0) {
            Write-Host "  WARNING: AuditID missing - export cannot link NCR list by AuditID."
            Show-RelevantSharePointFieldKeys $audits[0] 'Audit sample'
        }

        Write-Host "  NCR fields (Created in month):"
        Write-Host "    Comment:           $(Get-FieldPopulationCount $ncrInMonth @('Comment'))"
        Write-Host "    Cause:             $(Get-FieldPopulationCount $ncrInMonth @('Cause'))"
        Write-Host "    CorrectiveAction:  $(Get-FieldPopulationCount $ncrInMonth @('CorrectiveAction', 'Corrective Action'))"
        Write-Host "    NCRClosedDate:     $(Get-FieldPopulationCount $ncrInMonth @('NCRClosedDate', 'NCR Closed Date'))"

        $auditIds = @($audits | ForEach-Object { Get-ItemField $_ @('AuditID', 'AuditId') } |
            Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | Select-Object -Unique)
        Write-Host ""
        Write-Host "  Export path: NCR rows linked by AuditID ($(Get-CollectionCount $auditIds) unique audit IDs)..."
        $auditIdSet = @{}
        foreach ($id in $auditIds) { $auditIdSet[[string]$id] = $true }
        $ncrByAuditId = @($(Ensure-Array $ncrAll) | Where-Object {
            $id = [string](Get-ItemField $_ @('AuditID', 'AuditId'))
            $auditIdSet.ContainsKey($id)
        })
        Write-Host "    NCR rows matched in memory: $(Get-CollectionCount $ncrByAuditId)"
        Write-Host "    with Cause:            $(Get-FieldPopulationCount $ncrByAuditId @('Cause'))"
        Write-Host "    with Comment:          $(Get-FieldPopulationCount $ncrByAuditId @('Comment'))"
        Write-Host "    with CorrectiveAction: $(Get-FieldPopulationCount $ncrByAuditId @('CorrectiveAction', 'Corrective Action'))"
        Write-Host "    with NCRClosedDate:    $(Get-FieldPopulationCount $ncrByAuditId @('NCRClosedDate', 'NCR Closed Date'))"

        if ((Get-CollectionCount $ncrByAuditId) -gt 0) {
            Write-Host ""
            Write-Host "  Sample NCR items (would populate Comment / Root Cause / Days to close):"
            $ncrByAuditId | Select-Object -First 5 | ForEach-Object {
                [PSCustomObject]@{
                    AuditID          = Get-ItemField $_ @('AuditID', 'AuditId')
                    JobNumber        = Get-ItemField $_ @('jobNumber', 'JobNumber')
                    Question         = Get-ItemField $_ @('Question')
                    Comment          = Get-ItemField $_ @('Comment')
                    Cause            = Get-ItemField $_ @('Cause')
                    CorrectiveAction = Get-ItemField $_ @('CorrectiveAction', 'Corrective Action')
                    NCRClosedDate    = Get-ItemField $_ @('NCRClosedDate', 'NCR Closed Date')
                }
            } | Format-Table -AutoSize -Wrap
        } elseif ((Get-CollectionCount $ncrInMonth) -gt 0 -and (Get-CollectionCount $auditIds) -gt 0) {
            $ncrAuditIds = @($ncrInMonth | ForEach-Object { Get-ItemField $_ @('AuditID', 'AuditId') } |
                Where-Object { $_ } | Select-Object -Unique)
            $overlap = @($ncrAuditIds | Where-Object { $_ -in $auditIds })
            Write-Host ""
            Write-Host "  NOTE: NCR items exist by Created date but AuditID fetch returned 0."
            Write-Host "    NCR AuditIDs in month: $(Get-CollectionCount $ncrAuditIds), overlap with audits: $(Get-CollectionCount $overlap)"
            if ((Get-CollectionCount $ncrAuditIds) -gt 0) {
                Write-Host "    Sample NCR AuditID: $($ncrAuditIds[0])"
                Write-Host "    Sample audit AuditID: $($auditIds[0])"
            }
        } elseif ((Get-CollectionCount $ncrInMonth) -eq 0) {
            Write-Host ""
            Write-Host "  No NCR list items Created in this month."
        }
    }

    Write-Host ""
    Write-Host "=== Investigation complete (read-only, no SharePoint changes) ==="
}

#endregion

#region Main

$configPath = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'NcrExport.config.ps1'
if (Test-Path $configPath) {
    . $configPath
    if (-not $ClientId -and $Script:NcrExportClientId) { $ClientId = $Script:NcrExportClientId }
    if ($Script:NcrExportTenant) { $Tenant = $Script:NcrExportTenant }
}

$authMode = if ($UseWebLogin) {
    'Web'
} elseif (-not [string]::IsNullOrWhiteSpace($ClientId)) {
    if ($UseDeviceLogin) { 'PnP-Device' } else { 'PnP-Interactive' }
} else {
    'Graph'
}

$auditFields = @(
    'JobNumber', 'Results2', 'ChecklistType', 'AuditStatus', 'Comment', 'CSA',
    'Audit_x0020_Type', 'AuditID', 'AuditorName', 'TechName', 'ContractingCompany', 'Created'
)
$ncrFields = @(
    'jobNumber', 'Question', 'Checklist', 'Categorisation', 'TechName', 'ContractorName',
    'Comment', 'Created', 'Modified', 'NCRClosedDate', 'AuditorName', 'Cause', 'CSA',
    'Audit_x0020_Type', 'Severity', 'CorrectiveAction', 'AuditID'
)

if ($InvestigateNcrFields) {
    Write-Host "=== NCR Field Investigation (read-only) ==="
    Write-Host "Months: $($InvestigateMonths -join ', ')"
    Write-Host "Auth:   $authMode"
    Write-Host ""
    if ($authMode -eq 'Graph') {
        Connect-GraphForExport -SiteUrl $SiteUrl -Tenant $Tenant -UserEmail $UserEmail
    } else {
        Connect-GuardiansPost -Url $SiteUrl -ClientId $ClientId -Tenant $Tenant -UserEmail $UserEmail `
            -Interactive:($authMode -eq 'PnP-Interactive') -DeviceLogin:($authMode -eq 'PnP-Device') `
            -WebLogin:($authMode -eq 'Web') -ForceReconnect:$ForceReconnect
    }
    Invoke-NcrFieldInvestigation -Months $InvestigateMonths -AuditListId $AuditListId `
        -NcrListId $NcrListId -AuditFields $auditFields -NcrFields $ncrFields
    exit 0
}

$range = Get-ReportMonthRange -MonthString $ReportMonth
$timestamp = Get-Date -Format 'yyyyMMddHHmmss'
$ncrFileName = "DWN_NCRDATA_D_$($range.MonthStart)_$timestamp.csv"
$qaFileName = "DWN_NCRDATA_QA_$($range.MonthStart)_$timestamp.csv"
$ncrPath = Join-Path $OutputPath $ncrFileName
$qaPath = Join-Path $OutputPath $qaFileName

Write-Host "=== NCR Export ==="
Write-Host "Reporting month: $($range.MonthLabel)"
Write-Host "Date range:      $($range.Start.ToString('yyyy-MM-dd')) to $($range.End.ToString('yyyy-MM-dd')) (inclusive)"
Write-Host "Output:          $OutputPath"
Write-Host "Auth:            $authMode"
Write-Host ""

if ($authMode -eq 'Graph') {
    Connect-GraphForExport -SiteUrl $SiteUrl -Tenant $Tenant -UserEmail $UserEmail
} else {
    Connect-GuardiansPost -Url $SiteUrl -ClientId $ClientId -Tenant $Tenant -UserEmail $UserEmail `
        -Interactive:($authMode -eq 'PnP-Interactive') -DeviceLogin:($authMode -eq 'PnP-Device') `
        -WebLogin:($authMode -eq 'Web') -ForceReconnect:$ForceReconnect
}

if ($ConnectOnly) {
    Write-Host "Connection test: reading 5 sample audit list items..."
    $probe = @(Test-ListReadProbe -ListId $AuditListId)
    Write-Host "  Loaded $(Get-CollectionCount $probe) items"
    if ((Get-CollectionCount $probe) -gt 0) {
        $probe | ForEach-Object {
            Write-Host "    Created=$(Get-ItemField $_ @('Created')) Checklist=$(Get-ItemField $_ @('ChecklistType')) Status=$(Get-ItemField $_ @('AuditStatus'))"
        }
    } else {
        Write-Host "  FAIL - zero items returned"
        exit 1
    }
    Write-Host "Connection test OK."
    exit 0
}

Write-Host "Fetching audit items..."
$allAudits = Get-ListItemsInRange -ListId $AuditListId -Start $range.Start -End $range.End -Fields $auditFields

$audits = @($allAudits | Where-Object {
    Test-IsPnPListItem $_
} | Where-Object {
    $status = Get-ItemField $_ @('AuditStatus')
    $checklist = Get-ItemField $_ @('ChecklistType')
    $status -in @('Completed', 'Complete') -and $checklist -in $Script:ValidChecklistTypes
})
Write-Host "  Audits after checklist/status filter: $(Get-CollectionCount $audits)"

if ((Get-CollectionCount $audits) -eq 0) {
    if ((Get-CollectionCount $allAudits) -gt 0) {
        Write-Host "  Sample date-matched items (checklist/status values in SharePoint):"
        $allAudits | Select-Object -First 5 | ForEach-Object {
            $cl = Get-ItemField $_ @('ChecklistType')
            $st = Get-ItemField $_ @('AuditStatus')
            $cr = Get-ItemField $_ @('Created')
            Write-Host "    Created=$cr ChecklistType='$cl' AuditStatus='$st'"
        }
    }
    throw @"
No completed audits found for $($range.MonthLabel).

If 'Loaded N items via paging' shows N much smaller than the list item count, your account may only see a subset of items.
Run .\Test-NcrSharePoint.ps1 in this same PowerShell session to diagnose list access and date filters.
"@
}

Write-Host "Fetching NCR items by AuditID..."
$auditIds = @(Get-FlatAuditIdList @($audits | ForEach-Object { Get-ItemField $_ @('AuditID') } | Where-Object { $_ } | Select-Object -Unique))
$ncrItems = Unwrap-ListResult (Get-ListItemsByAuditIds -ListId $NcrListId -AuditIds $auditIds -Fields $ncrFields)
Write-Host "  NCR items for $(Get-CollectionCount $auditIds) audits: $(Get-CollectionCount $ncrItems)"

$auditContextById = Build-AuditContextByAuditId -Audits $audits
$ncrFieldOverlay = Build-NcrFieldOverlayMap -NcrItems $ncrItems -AuditContextById $auditContextById
Write-Host "  NCR field overlay keys: $($ncrFieldOverlay.Count)"

Write-Host "Building rows from audits (Results2)..."
$auditRows = [System.Collections.Generic.List[object]]::new()
$seenAuditIds = @{}
foreach ($audit in $audits) {
    $auditId = Get-ItemField $audit @('AuditID')
    if ($auditId -and $seenAuditIds.ContainsKey($auditId)) { continue }
    if ($auditId) { $seenAuditIds[$auditId] = $true }
    $jobNumber = [string](Get-ItemField $audit @('JobNumber'))
    $checklist = [string](Get-ItemField $audit @('ChecklistType'))
    $sow = Map-StatementOfWork $checklist
    $technician = (Get-LookupText (Get-ItemField $audit @('TechName'))) +
        [string](Get-ItemField $audit @('ContractingCompany'))
    $auditor = Get-LookupText (Get-ItemField $audit @('AuditorName'))
    $auditType = Get-ItemField $audit @('Audit_x0020_Type', 'Audit Type')

    foreach ($r in (Parse-Results2Rows -AuditItem $audit -JobNumber $jobNumber -Sow $sow `
            -Technician $technician -Comment (Get-ItemField $audit @('Comment')) `
            -Auditor $auditor -Csa (Get-ItemField $audit @('CSA')) -AuditType $auditType)) {
        $auditRows.Add($r) | Out-Null
    }
}
Write-Host "  Audit-derived rows: $($auditRows.Count)"

Write-Host "Building rows from NCR list..."
$ncrRows = @($ncrItems | ForEach-Object { Convert-NcrItemToRow -Item $_ -AuditContextById $auditContextById } | Where-Object { $null -ne $_ })
Write-Host "  NCR-derived rows: $(Get-CollectionCount $ncrRows)"

Write-Host "Merging and deduplicating (SearchKey|Auditor, NCR rows first)..."
$merged = Merge-AndDedupeRows -NcrRows $ncrRows -AuditRows $auditRows
Write-Host "  Final rows: $($merged.Rows.Count)"
Write-Host "  Skipped invalid rows (empty Job Number, Search Key, or Technician): $($merged.SkippedInvalid)"
Write-Host "  QA issues (duplicates skipped): $(@($merged.QaIssues | Where-Object { $_.'Issue Type' -eq 'Duplicate SearchKey+Auditor' }).Count)"

Write-Host "Applying NCR field overlay (Comment, Days to close, Root Cause, Corrective Action)..."
$overlayStats = Apply-NcrFieldOverlay -Rows $merged.Rows -OverlayMap $ncrFieldOverlay
Write-Host "  Rows updated: $($overlayStats.RowsUpdated); fields set: $($overlayStats.FieldsSet)"
$ncrCommentRows = @($merged.Rows | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_.Comment) }).Count
$ncrCauseRows = @($merged.Rows | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_.'Root Cause') }).Count
Write-Host "  Rows with Comment: $ncrCommentRows; Root Cause: $ncrCauseRows"

Write-Host "Removing duplicate question rows for deprioritized auditors (Jannie De Wit, Doug Power, Walter McIndoe)..."
$deprioritizedRemoved = Remove-DeprioritizedAuditorDuplicates -Rows $merged.Rows -QaIssues $merged.QaIssues
Write-Host "  Deprioritized auditor rows removed: $deprioritizedRemoved"
Write-Host "  Final rows after deprioritized-auditor cleanup: $($merged.Rows.Count)"

$inferredAdded = Add-InferredQuestionRows -Rows $merged.Rows
Write-Host "  Inferred question rows added (110.051 / 14.007): $inferredAdded"
Write-Host "  Export rows: $($merged.Rows.Count)"

if (-not (Test-Path $OutputPath)) {
    New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null
}

Write-Host "Writing $ncrFileName ..."
Export-NcrCsv -Rows $merged.Rows -Path $ncrPath

Write-Host "Writing $qaFileName ..."
$merged.QaIssues | Export-Csv -Path $qaPath -NoTypeInformation -Encoding UTF8

Write-Host ""
Write-Host "Done."
Write-Host "  NCR: $ncrPath"
Write-Host "  QA:  $qaPath"

if ($Validate) {
    Write-Host ""
    $validator = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'Validate-NcrReport.ps1'
    if (Test-Path $validator) {
        & $validator -CsvPath $ncrPath
    } else {
        Write-Warning "Validate-NcrReport.ps1 not found; skipping validation."
    }
}

#endregion

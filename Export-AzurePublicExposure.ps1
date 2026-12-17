#Requires -Version 7.0
<#
.SYNOPSIS
Exports every public IP address and public network endpoint across Azure subscriptions to an Excel workbook.

.DESCRIPTION
Reads the two-column subscription CSV created by Export-AccessibleSubscriptions.ps1
and builds a read-only inventory with two complementary views:

1. Public IP resources (Microsoft.Network/publicIPAddresses and publicIPPrefixes),
   each mapped to the service that owns it: VM, VMSS, load balancer frontend,
   AKS cluster and Kubernetes service, Application Gateway, VPN/ExpressRoute
   gateway, Azure Firewall (with DNAT rules), Bastion, NAT gateway, API
   Management, Cloud Services, services owning a managed resource group, or
   idle. Instance-level VMSS public IPs (including AKS node public IPs) and
   vWAN hub firewall/VPN gateway IPs, which are not ARM Public IP resources,
   are listed too.
2. PaaS public endpoints that do not use a Public IP resource in the subscription
   (App Service, Storage, SQL, Key Vault, Cosmos DB, Redis, Event Hubs, Service
   Bus, Cognitive Services, Azure AI Search, Machine Learning, ACR, MySQL and
   PostgreSQL flexible and single servers, ACI, AKS API server, APIM, ASE,
   Container Apps, Logic Apps, Synapse, Databricks, HDInsight, Service Fabric,
   Batch accounts and pools, Spring Apps, ML online endpoints and computes,
   Log Analytics, Application Insights, Traffic Manager, CDN endpoints, and
   any other resource type that exposes a public network access setting).
3. A public IP mapping sheet with one row per public IP + DNS name + resource.
   It combines Public IP resources and their DNS labels, platform IPs returned by
   the service APIs (App Service, APIM, ASE, ACI), every endpoint host name
   resolved through DNS (default and custom domains), and A/AAAA/CNAME/alias
   records in public Azure DNS zones of the listed subscriptions.

Every row is classified as 开放 (open to the internet), 受限 (public endpoint
restricted by IP allow-list, service tags or NSG sources), 关闭 (no public
inbound path), or an informational state such as 仅出站, 闲置 or 未分配IP.
The classification reads configured network rules; it does not send traffic
to the endpoints.

The Azure CLI current cloud and login are used. Tokens are requested per tenant,
so the input CSV can contain subscriptions from several tenants. Resource Graph
is used for bulk inventory and ARM REST is used only for settings that Resource
Graph does not return (App Service access restrictions, SQL/Redis/MySQL/PostgreSQL/
Synapse firewall rules, Event Hubs/Service Bus network rule sets, ASE networking,
firewall policy DNAT rules, VMSS instance public IPs, ML endpoints and computes,
Batch pools, Spring apps, DNS zone record sets).

Required permissions: Reader on every subscription to be inventoried.
Required tools: PowerShell 7, Azure CLI. The ImportExcel module is used to write
the .xlsx workbook; when it is not installed, each sheet is written as a UTF-8
CSV file in a folder next to OutputPath instead.

.PARAMETER InputPath
Subscription list file: a CSV created by Export-AccessibleSubscriptions.ps1 with
exactly two columns, in order: SubscriptionName, SubscriptionId.

.PARAMETER SubscriptionId
One or more subscription IDs to inventory instead of a list file, for example
-SubscriptionId 'id1' or -SubscriptionId 'id1','id2'. A comma-separated string
is also accepted. Subscription names are read from the Azure CLI login.

.PARAMETER OutputPath
Excel workbook path (.xlsx). Defaults to a timestamped file beside this script.
The file must not already exist.

.PARAMETER DnsServer
Public DNS server used first to resolve endpoint host names. Defaults to
223.5.5.5. When it is unreachable, DnsOverHttpsUrl is used, then the system
resolver. Public resolvers are preferred so that private DNS zones on the
corporate network do not return private endpoint addresses.

.PARAMETER DnsOverHttpsUrl
JSON DNS-over-HTTPS endpoint used when DnsServer is unreachable. Defaults to
https://dns.alidns.com/resolve.

.PARAMETER SkipDnsResolution
Do not resolve endpoint host names. The mapping sheet then contains only Public
IP resources, platform IPs returned by APIs, and A records in Azure DNS zones.

.PARAMETER CachePath
Folder where the collected raw data is saved as JSON (Resource Graph results,
REST responses including failures, DNS results and run metadata). Defaults to a
folder named after OutputPath with a "-cache" suffix. Use it with FromCache to
rebuild the workbook without querying Azure again.

.PARAMETER FromCache
Rebuild the workbook from a cache folder written by an earlier run, without
signing in to Azure or sending any Azure request. Host names that are not in
the cache are resolved live unless SkipDnsResolution is set. REST requests that
the current script needs but the cache does not contain are reported on the
错误明细 sheet; collect again to fill them.

.PARAMETER LogPath
Debug log path. Defaults to OutputPath with a .log extension. The log records
every Resource Graph query and REST call (status, duration, retries), DNS
results, step durations, and the script stack for unexpected errors. Use
-Verbose to also print the debug lines to the console.

.EXAMPLE
    .\Export-AccessibleSubscriptions.ps1 -OutputPath .\subscriptions.csv
    .\Export-AzurePublicExposure.ps1 -InputPath .\subscriptions.csv -OutputPath .\public-exposure.xlsx

.EXAMPLE
    .\Export-AzurePublicExposure.ps1 -InputPath .\subscriptions.csv -DnsServer 114.114.114.114

.EXAMPLE
    .\Export-AzurePublicExposure.ps1 -SubscriptionId 'f1a8cb7d-91a8-4e36-a079-321438c6ef6a' -OutputPath .\asr-0001.xlsx

.EXAMPLE
    .\Export-AzurePublicExposure.ps1 -SubscriptionId 'f1a8cb7d-91a8-4e36-a079-321438c6ef6a', '383664dd-a4be-45fa-83c1-68cc4d47cc87'

.EXAMPLE
    .\Export-AzurePublicExposure.ps1 -FromCache .\public-exposure-cache -OutputPath .\public-exposure-rebuilt.xlsx
#>

[CmdletBinding(DefaultParameterSetName = 'Collect')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'Collect')]
    [ValidateNotNullOrEmpty()]
    [string] $InputPath,

    [Parameter(Mandatory = $true, ParameterSetName = 'Subscription')]
    [ValidateNotNullOrEmpty()]
    [string[]] $SubscriptionId,

    [Parameter(Mandatory = $true, ParameterSetName = 'Cache')]
    [ValidateNotNullOrEmpty()]
    [string] $FromCache,

    [ValidateNotNullOrEmpty()]
    [string] $OutputPath = (Join-Path $PSScriptRoot ("public-exposure-{0}.xlsx" -f (Get-Date -Format 'yyyyMMdd-HHmmss-fff'))),

    [string] $DnsServer = '223.5.5.5',

    [string] $DnsOverHttpsUrl = 'https://dns.alidns.com/resolve',

    [switch] $SkipDnsResolution,

    [Parameter(ParameterSetName = 'Collect')]
    [Parameter(ParameterSetName = 'Subscription')]
    [string] $CachePath,

    [string] $LogPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:StatusOpen = '开放'
$script:StatusRestricted = '受限'
$script:StatusClosed = '关闭'
$script:StatusOutboundOnly = '仅出站'
$script:StatusIdle = '闲置'
$script:StatusUnallocated = '未分配IP'
$script:StatusUnknown = '待确认'
$script:StatusOrder = @($script:StatusOpen, $script:StatusRestricted, $script:StatusClosed, $script:StatusOutboundOnly, $script:StatusIdle, $script:StatusUnallocated, $script:StatusUnknown)

$script:TokenCache = @{}
$script:Issues = [System.Collections.Generic.List[object]]::new()
$script:FailedSubscriptionIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$script:SubscriptionNames = @{}
$script:TenantGroups = @()
$script:ArmEndpoint = ''
$script:DnsCache = @{}
$script:LogFile = $null
$script:CurrentStep = '启动'
$script:StepTimer = [System.Diagnostics.Stopwatch]::StartNew()
$script:RunTimer = [System.Diagnostics.Stopwatch]::StartNew()
$script:ArmCallCount = 0
$script:ArmRetryCount = 0
$script:CacheMode = 'none'
$script:CacheDir = $null
$script:RestCache = @{}
$script:CollectionIssues = @()
$script:CacheSchemaVersion = 1

# Writes a timestamped line to the log file. INFO goes to the console, WARN to the warning
# stream, DEBUG only to the verbose stream (shown with -Verbose).
function Write-Log {
    param(
        [Parameter(Position = 0)] [string] $Message,
        [ValidateSet('DEBUG', 'INFO', 'WARN', 'ERROR')] [string] $Level = 'DEBUG'
    )

    $line = '[{0}] [{1,-5}] [{2}] {3}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss.fff'), $Level, $script:CurrentStep, $Message
    if ($script:LogFile) {
        try { [System.IO.File]::AppendAllText($script:LogFile, $line + [Environment]::NewLine, [System.Text.Encoding]::UTF8) } catch { }
    }
    switch ($Level) {
        'INFO' { Write-Host $Message }
        'WARN' { Write-Warning $Message }
        'ERROR' { Write-Host $Message -ForegroundColor Red }
        default { Write-Verbose $line }
    }
}

function Start-Step {
    param([string] $Name)

    if ($script:CurrentStep -ne '启动') {
        Write-Log "步骤结束，用时 $([math]::Round($script:StepTimer.Elapsed.TotalSeconds, 1)) 秒"
    }
    $script:CurrentStep = $Name
    $script:StepTimer.Restart()
    Write-Log '步骤开始'
}

function Get-ShortUri {
    param([string] $Uri)

    ($Uri -replace '^https?://[^/]+', '' -replace '/subscriptions/([0-9a-f]{8})[0-9a-f-]{28}', '/subscriptions/$1…')
}

#region Generic helpers

function Confirm-InventoryAzureCli {
    if (-not (Get-Command az -ErrorAction SilentlyContinue)) {
        throw 'Azure CLI (az) was not found on PATH. Install Azure CLI and log in to the correct cloud first.'
    }
}

function Invoke-InventoryAzJson {
    param([string[]] $Arguments)

    $previousNativeCommandPreference = $PSNativeCommandUseErrorActionPreference
    $previousErrorActionPreference = $ErrorActionPreference
    try {
        $PSNativeCommandUseErrorActionPreference = $false
        $ErrorActionPreference = 'Continue'
        $response = & az @Arguments --output json --only-show-errors 2>&1
        $exitCode = $LASTEXITCODE
    }
    finally {
        $PSNativeCommandUseErrorActionPreference = $previousNativeCommandPreference
        $ErrorActionPreference = $previousErrorActionPreference
    }

    $responseText = ($response | Out-String).Trim()
    if ($exitCode -ne 0) {
        throw "Azure CLI exited with code ${exitCode}: $responseText"
    }
    if (-not $responseText) {
        throw 'Azure CLI returned an empty response.'
    }

    ConvertFrom-Json -InputObject $responseText
}

function Resolve-InventoryOutputPath {
    param(
        [string] $OutputPath,
        [string] $InputPath
    )

    $resolvedOutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
    if ([System.IO.Path]::GetExtension($resolvedOutputPath) -ne '.xlsx') {
        throw 'OutputPath must be an .xlsx file.'
    }
    if ($InputPath -and $InputPath -eq $resolvedOutputPath) {
        throw 'InputPath and OutputPath must be different files.'
    }
    if (Test-Path -LiteralPath $resolvedOutputPath) {
        throw "Output already exists. Choose a different OutputPath: $resolvedOutputPath"
    }
    $resolvedOutputPath
}

function ConvertTo-InventorySubscription {
    param(
        [string] $SubscriptionName,
        [string] $SubscriptionId,
        [string] $ErrorMessage
    )

    $subscriptionName = $SubscriptionName.Trim()
    $subscriptionId = $SubscriptionId.Trim()
    $parsedId = [guid]::Empty
    if (-not $subscriptionName -or -not [guid]::TryParseExact($subscriptionId, 'D', [ref] $parsedId) -or $parsedId -eq [guid]::Empty) {
        throw $ErrorMessage
    }
    [PSCustomObject][ordered]@{
        SubscriptionName = $subscriptionName
        SubscriptionId = $parsedId.ToString()
    }
}

function Get-Value {
    param(
        [object] $InputObject,
        [string[]] $Path
    )

    $value = $InputObject
    foreach ($segment in $Path) {
        if ($null -eq $value) {
            return $null
        }
        if ($value -is [System.Collections.IDictionary]) {
            $value = if ($value.Contains($segment)) { $value[$segment] } else { $null }
            continue
        }
        $property = $value.PSObject.Properties[$segment]
        $value = if ($property) { $property.Value } else { $null }
    }
    $value
}

# Emits the non-null elements of an array-valued property; callers wrap the call in @().
function Get-Array {
    param(
        [object] $InputObject,
        [string[]] $Path
    )

    $value = if ($Path) { Get-Value -InputObject $InputObject -Path $Path } else { $InputObject }
    @($value) | Where-Object { $null -ne $_ }
}

function Get-Key {
    param([string] $Value)

    if ($Value) { $Value.ToLowerInvariant() } else { '' }
}

function Get-ParentResourceId {
    param([string] $ResourceId)

    if ($ResourceId -match '^(/subscriptions/[^/]+/resourceGroups/[^/]+/providers/[^/]+/[^/]+/[^/]+)') {
        return $Matches[1]
    }
    $null
}

function Get-ResourceTypeFromId {
    param([string] $ResourceId)

    if ($ResourceId -match '/providers/([^/]+/[^/]+)/') {
        return $Matches[1].ToLowerInvariant()
    }
    ''
}

function Get-ResourceNameFromId {
    param([string] $ResourceId)

    if ($ResourceId) {
        return [System.Uri]::UnescapeDataString(($ResourceId.TrimEnd('/') -split '/')[-1])
    }
    ''
}

function Get-ResourceGroupFromId {
    param([string] $ResourceId)

    if ($ResourceId -match '/resourceGroups/([^/]+)') {
        return [System.Uri]::UnescapeDataString($Matches[1])
    }
    ''
}

function Join-Text {
    param(
        [object[]] $Items,
        [int] $Max = 50
    )

    $list = @($Items | Where-Object { $null -ne $_ -and "$_".Trim() } | ForEach-Object { "$_".Trim() } | Select-Object -Unique)
    if ($list.Count -gt $Max) {
        return (($list[0..($Max - 1)]) -join '; ') + "; …（共 $($list.Count) 项）"
    }
    $list -join '; '
}

function Format-Tags {
    param([object] $Tags)

    if ($null -eq $Tags) {
        return ''
    }
    $pairs = if ($Tags -is [System.Collections.IDictionary]) {
        $Tags.GetEnumerator() | ForEach-Object { "$($_.Key)=$($_.Value)" }
    }
    else {
        $Tags.PSObject.Properties | ForEach-Object { "$($_.Name)=$($_.Value)" }
    }
    Join-Text -Items @($pairs) -Max 100
}

function Get-TagValue {
    param(
        [object] $Tags,
        [string] $Name
    )

    if ($null -eq $Tags) {
        return ''
    }
    $match = $Tags.PSObject.Properties | Where-Object { $_.Name -ieq $Name } | Select-Object -First 1
    if ($match) { [string] $match.Value } else { '' }
}

function Test-PrivateIp {
    param([string] $Address)

    $ip = $null
    if (-not [System.Net.IPAddress]::TryParse($Address.Trim(), [ref] $ip)) {
        return $false
    }
    if ($ip.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork) {
        $b = $ip.GetAddressBytes()
        return ($b[0] -eq 10) -or ($b[0] -eq 127) -or ($b[0] -eq 172 -and $b[1] -ge 16 -and $b[1] -le 31) -or
            ($b[0] -eq 192 -and $b[1] -eq 168) -or ($b[0] -eq 100 -and $b[1] -ge 64 -and $b[1] -le 127) -or
            ($b[0] -eq 169 -and $b[1] -eq 254)
    }
    $ip.IsIPv6LinkLocal -or $ip.IsIPv6SiteLocal -or [System.Net.IPAddress]::IsLoopback($ip) -or (($ip.GetAddressBytes()[0] -band 0xFE) -eq 0xFC)
}

function Format-Bool {
    param([object] $Value)

    if ($null -eq $Value -or "$Value" -eq '') { return '未设置' }
    if ("$Value" -in 'True', '1') { return '是' }
    if ("$Value" -in 'False', '0') { return '否' }
    "$Value"
}

function Get-ExposureFlag {
    param([string] $Status)

    if ($Status -in $script:StatusOpen, $script:StatusRestricted) { return '是' }
    if ($Status -eq $script:StatusUnknown) { return $script:StatusUnknown }
    '否'
}

function Get-SubscriptionName {
    param([string] $SubscriptionId)

    $name = $script:SubscriptionNames[(Get-Key $SubscriptionId)]
    if ($name) { $name } else { $SubscriptionId }
}

function Add-Issue {
    param(
        [string] $SubscriptionId,
        [string] $Step,
        [string] $Resource,
        [string] $Message,
        [switch] $SubscriptionFailed
    )

    $script:Issues.Add([PSCustomObject][ordered]@{
            订阅名称 = Get-SubscriptionName $SubscriptionId
            订阅ID = $SubscriptionId
            步骤 = $Step
            资源 = $Resource
            错误信息 = $Message
        })
    if ($SubscriptionFailed -and $SubscriptionId) {
        [void] $script:FailedSubscriptionIds.Add($SubscriptionId)
    }
    Write-Log -Level WARN "[$Step] $(if ($Resource) { "$Resource : " })$Message"
}

#endregion

#region ARM access

function Get-ArmToken {
    param([string] $TenantId)

    $cached = $script:TokenCache[$TenantId]
    if ($cached -and $cached.ExpiresOn -gt [DateTimeOffset]::UtcNow.AddMinutes(5)) {
        return $cached.Token
    }
    $token = Invoke-InventoryAzJson -Arguments @('account', 'get-access-token', '--tenant', $TenantId)
    $expiresOn = [DateTimeOffset]::UtcNow.AddMinutes(30)
    $epoch = Get-Value $token 'expires_on'
    if ($epoch) {
        $expiresOn = [DateTimeOffset]::FromUnixTimeSeconds([int64] $epoch)
    }
    $script:TokenCache[$TenantId] = [PSCustomObject]@{ Token = [string] $token.accessToken; ExpiresOn = $expiresOn }
    [string] $token.accessToken
}

function Invoke-ArmRequest {
    param(
        [string] $TenantId,
        [string] $Uri,
        [string] $Method = 'GET',
        [object] $Body
    )

    $url = if ($Uri -match '^https?://') { $Uri } else { $script:ArmEndpoint + $Uri }
    $shortUri = Get-ShortUri $Uri
    $jsonBody = if ($null -ne $Body) { $Body | ConvertTo-Json -Depth 20 -Compress } else { $null }
    for ($attempt = 1; ; $attempt++) {
        $httpStatus = 0
        $responseHeaders = $null
        $script:ArmCallCount++
        $timer = [System.Diagnostics.Stopwatch]::StartNew()
        $request = @{
            Method = $Method
            Uri = $url
            Headers = @{ Authorization = "Bearer $(Get-ArmToken -TenantId $TenantId)" }
            SkipHttpErrorCheck = $true
            StatusCodeVariable = 'httpStatus'
            ResponseHeadersVariable = 'responseHeaders'
        }
        if ($jsonBody) {
            $request.Body = [System.Text.Encoding]::UTF8.GetBytes($jsonBody)
            $request.ContentType = 'application/json; charset=utf-8'
        }
        try {
            $response = Invoke-RestMethod @request
        }
        catch {
            Write-Log "$Method $shortUri 第 $attempt 次请求异常（$([int]$timer.ElapsedMilliseconds) ms）：$($_.Exception.Message)"
            if ($attempt -lt 4) {
                $script:ArmRetryCount++
                Start-Sleep -Seconds ([math]::Pow(2, $attempt))
                continue
            }
            throw "$Method $Uri failed: $($_.Exception.Message)"
        }
        $requestId = if ($responseHeaders -and $responseHeaders.ContainsKey('x-ms-request-id')) { "$(@($responseHeaders['x-ms-request-id'])[0])" } else { '' }
        Write-Log "$Method $shortUri → HTTP $httpStatus，$([int]$timer.ElapsedMilliseconds) ms$(if ($attempt -gt 1) { "，第 $attempt 次" })$(if ($requestId -and $httpStatus -ge 400) { "，request-id $requestId" })"

        if ($httpStatus -ge 200 -and $httpStatus -lt 300) {
            return $response
        }
        if ($httpStatus -eq 401 -and $attempt -eq 1) {
            Write-Log '收到 401，刷新访问令牌后重试'
            $script:TokenCache.Remove($TenantId)
            continue
        }
        if (($httpStatus -eq 429 -or $httpStatus -ge 500) -and $attempt -lt 6) {
            $delay = [math]::Min(60, [math]::Pow(2, $attempt))
            $retryAfter = if ($responseHeaders -and $responseHeaders.ContainsKey('Retry-After')) { "$(@($responseHeaders['Retry-After'])[0])" } else { '' }
            $parsed = 0
            if ([int]::TryParse($retryAfter, [ref] $parsed) -and $parsed -gt 0) {
                $delay = [math]::Min(120, $parsed)
            }
            $script:ArmRetryCount++
            Write-Log "HTTP $httpStatus，$delay 秒后重试"
            Start-Sleep -Seconds $delay
            continue
        }
        $message = Get-Value $response 'error', 'message'
        if (-not $message) { $message = Get-Value $response 'Message' }
        $details = @(Get-Array $response 'error', 'details' | ForEach-Object { "$(Get-Value $_ 'code'): $(Get-Value $_ 'message')$(if (Get-Value $_ 'token') { " 位置 $(Get-Value $_ 'line'):$(Get-Value $_ 'characterPositionInLine') '$(Get-Value $_ 'token')'" })" } | Select-Object -Unique -First 3)
        if ($details) { $message = "$message $($details -join ' | ')" }
        if (-not $message) {
            $message = ($response | Out-String).Trim()
        }
        throw "HTTP $httpStatus ($Method $Uri): $message"
    }
}

function Get-ArmList {
    param(
        [string] $TenantId,
        [string] $Uri
    )

    $next = $Uri
    while ($next) {
        $page = Invoke-ArmRequest -TenantId $TenantId -Uri $next
        Get-Array $page 'value'
        $next = [string] (Get-Value $page 'nextLink')
    }
}

function Invoke-ResourceGraph {
    param(
        [string] $TenantId,
        [string[]] $SubscriptionIds,
        [string] $Query
    )

    $skipToken = $null
    do {
        $options = [ordered]@{ '$top' = 1000; resultFormat = 'objectArray' }
        if ($skipToken) {
            $options['$skipToken'] = $skipToken
        }
        $body = [ordered]@{ subscriptions = @($SubscriptionIds); query = $Query; options = $options }
        $page = Invoke-ArmRequest -TenantId $TenantId -Method POST -Uri '/providers/Microsoft.ResourceGraph/resources?api-version=2022-10-01' -Body $body
        Get-Array $page 'data'
        $skipToken = [string] (Get-Value $page '$skipToken')
    } while ($skipToken)
}

# Runs one Resource Graph query for every tenant group and records failures per subscription.
function Get-InventoryData {
    param(
        [string] $Name,
        [string] $Query
    )

    Write-Log -Level INFO "Querying $Name..."
    $timer = [System.Diagnostics.Stopwatch]::StartNew()
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($group in $script:TenantGroups) {
        try {
            foreach ($row in @(Invoke-ResourceGraph -TenantId $group.TenantId -SubscriptionIds $group.SubscriptionIds -Query $Query)) {
                $rows.Add($row)
            }
        }
        catch {
            Write-Log "Resource Graph 查询 $Name 失败，查询语句：$($Query -replace '\s+', ' ')"
            foreach ($subscriptionId in $group.SubscriptionIds) {
                Add-Issue -SubscriptionId $subscriptionId -Step "Resource Graph: $Name" -Message $_.Exception.Message -SubscriptionFailed
            }
        }
    }
    Write-Log "$Name 返回 $($rows.Count) 行，$([int]$timer.ElapsedMilliseconds) ms"
    $rows.ToArray()
}

# Calls an ARM GET for one resource setting; failures are recorded and $null is returned.
function Get-ResourceSetting {
    param(
        [object] $Resource,
        [string] $Uri,
        [string] $Step,
        [switch] $List
    )

    $tenantId = $script:TenantBySubscription[(Get-Key $Resource.subscriptionId)]
    $cacheKey = "$(if ($List) { 'LIST' } else { 'GET' }) $Uri"
    if ($script:CacheMode -eq 'read') {
        $entry = $script:RestCache[$cacheKey]
        if ($null -eq $entry) {
            Write-Log "缓存中没有：$cacheKey"
            Add-Issue -SubscriptionId $Resource.subscriptionId -Step $Step -Resource $Resource.name -Message "缓存中没有这个请求（可能是脚本新增的采集项），请重新采集：$(Get-ShortUri $Uri)"
            return $null
        }
        if ($entry.ok) {
            if ($List) { return , @(Get-Array $entry 'value') }
            return $entry.value
        }
        Add-Issue -SubscriptionId $Resource.subscriptionId -Step $Step -Resource $Resource.name -Message "（缓存）$($entry.error)"
        return $null
    }
    try {
        $result = if ($List) { , @(Get-ArmList -TenantId $tenantId -Uri $Uri) } else { Invoke-ArmRequest -TenantId $tenantId -Uri $Uri }
        if ($script:CacheMode -eq 'write') {
            $script:RestCache[$cacheKey] = [PSCustomObject]@{ key = $cacheKey; ok = $true; value = $result; error = '' }
        }
        if ($List) { return , $result }
        return $result
    }
    catch {
        Write-Log "读取资源设置失败：$Step，资源 $($Resource.name)，$(Get-ShortUri $Uri)"
        if ($script:CacheMode -eq 'write') {
            $script:RestCache[$cacheKey] = [PSCustomObject]@{ key = $cacheKey; ok = $false; value = $null; error = $_.Exception.Message }
        }
        Add-Issue -SubscriptionId $Resource.subscriptionId -Step $Step -Resource $Resource.name -Message $_.Exception.Message
        return $null
    }
}

#endregion

#region Exposure rules

function New-Exposure {
    param(
        [string] $Status,
        [string] $Reason
    )

    [PSCustomObject]@{ Status = $Status; Reason = $Reason }
}

function Get-StatusRank {
    param([string] $Status)

    switch ($Status) {
        { $_ -eq $script:StatusOpen } { return 2 }
        { $_ -eq $script:StatusRestricted } { return 1 }
        default { return 0 }
    }
}

function Get-StatusFromRank {
    param([int] $Rank)

    @($script:StatusClosed, $script:StatusRestricted, $script:StatusOpen)[$Rank]
}

# Classifies an NSG or firewall source prefix as open (any internet address), restricted (specific
# public ranges or service tags) or internal (VNet/private ranges).
function Get-SourceClass {
    param([string] $Prefix)

    $value = $Prefix.Trim().ToLowerInvariant()
    if ($value -in '*', 'internet', 'any', '0.0.0.0/0', '::/0', '0.0.0.0-255.255.255.255') {
        return 'open'
    }
    if ($value -in 'virtualnetwork', 'azureloadbalancer') {
        return 'internal'
    }
    $address = ($value -split '[/-]')[0]
    $parsed = $null
    if ([System.Net.IPAddress]::TryParse($address, [ref] $parsed)) {
        if (Test-PrivateIp $address) { return 'internal' }
        return 'restricted'
    }
    'restricted'
}

function Test-OpenIpRange {
    param([string[]] $Ranges)

    foreach ($range in $Ranges) {
        if ((Get-SourceClass $range) -eq 'open') {
            return $true
        }
    }
    $false
}

# Evaluates PaaS firewall settings that follow the publicNetworkAccess + defaultAction + ipRules model.
function Get-FirewallExposure {
    param(
        [string] $PublicNetworkAccess,
        [string] $DefaultAction,
        [string[]] $IpRules = @(),
        [int] $VnetRuleCount = 0,
        [string] $ServiceNote = ''
    )

    $ipRules = @($IpRules | Where-Object { $_ })
    if ($PublicNetworkAccess -ieq 'Disabled') {
        return New-Exposure $script:StatusClosed '已禁用公网访问（publicNetworkAccess=Disabled）'
    }
    if ($PublicNetworkAccess -ieq 'SecuredByPerimeter') {
        return New-Exposure $script:StatusRestricted '由网络安全边界（NSP）控制公网访问'
    }
    if ($DefaultAction -ieq 'Deny') {
        if (Test-OpenIpRange $ipRules) {
            return New-Exposure $script:StatusOpen 'IP 白名单包含 0.0.0.0/0，等同于对所有公网开放'
        }
        if ($ipRules.Count -gt 0) {
            return New-Exposure $script:StatusRestricted "仅允许白名单内的 $($ipRules.Count) 条 IP/网段访问"
        }
        if ($ServiceNote) {
            return New-Exposure $script:StatusOpen $ServiceNote
        }
        if ($VnetRuleCount -gt 0) {
            return New-Exposure $script:StatusClosed "默认拒绝，只允许 $VnetRuleCount 个 VNet 子网访问"
        }
        return New-Exposure $script:StatusClosed '默认拒绝，未配置任何 IP 或 VNet 规则'
    }
    New-Exposure $script:StatusOpen '允许所有网络访问（未配置防火墙限制）'
}

# Evaluates SQL/MySQL/PostgreSQL/Redis style start-end firewall rules.
function Get-RangeFirewallExposure {
    param(
        [object[]] $Rules,
        [string] $StartProperty,
        [string] $EndProperty,
        [int] $VnetRuleCount = 0
    )

    $ranges = @(foreach ($rule in @($Rules)) {
            $start = [string] (Get-Value $rule 'properties', $StartProperty)
            $end = [string] (Get-Value $rule 'properties', $EndProperty)
            [PSCustomObject]@{ Name = [string] $rule.name; Start = $start; End = $end; Text = "$($rule.name): $start-$end" }
        })
    $allowAzure = @($ranges | Where-Object { $_.Start -eq '0.0.0.0' -and $_.End -eq '0.0.0.0' })
    $everything = @($ranges | Where-Object { $_.Start -eq '0.0.0.0' -and $_.End -eq '255.255.255.255' })
    $publicRanges = @($ranges | Where-Object { -not ($_.Start -eq '0.0.0.0' -and $_.End -eq '0.0.0.0') })
    $text = Join-Text -Items @($ranges | ForEach-Object Text)

    if ($everything.Count -gt 0) {
        return [PSCustomObject]@{ Exposure = New-Exposure $script:StatusOpen '防火墙规则允许 0.0.0.0-255.255.255.255（所有公网地址）'; Rules = $text }
    }
    if ($publicRanges.Count -gt 0) {
        $note = if ($allowAzure.Count -gt 0) { '；另外允许 Azure 服务访问' } else { '' }
        return [PSCustomObject]@{ Exposure = New-Exposure $script:StatusRestricted "仅允许 $($publicRanges.Count) 条防火墙规则中的 IP 段$note"; Rules = $text }
    }
    if ($allowAzure.Count -gt 0) {
        return [PSCustomObject]@{ Exposure = New-Exposure $script:StatusRestricted '仅允许 Azure 服务（含其他租户的 Azure 资源）访问'; Rules = $text }
    }
    if ($VnetRuleCount -gt 0) {
        return [PSCustomObject]@{ Exposure = New-Exposure $script:StatusClosed "无 IP 防火墙规则，只允许 $VnetRuleCount 个 VNet 子网访问"; Rules = $text }
    }
    [PSCustomObject]@{ Exposure = New-Exposure $script:StatusClosed '公网端点存在，但没有任何防火墙放行规则'; Rules = $text }
}

function Get-RuleSources {
    param([object] $Rule)

    @(@($Rule.source) + @(Get-Array $Rule 'sources')) | Where-Object { $_ }
}

function Get-RulePorts {
    param([object] $Rule)

    $ports = @(@($Rule.port) + @(Get-Array $Rule 'ports')) | Where-Object { $_ }
    if (-not $ports) { return '*' }
    $ports -join ','
}

# Approximates inbound internet exposure for a NIC from its NIC-level and subnet-level NSGs.
# Both levels must allow traffic; deny rules with a higher priority are not evaluated.
function Get-NsgExposure {
    param(
        [string] $NicNsgId,
        [string] $SubnetNsgId,
        [string] $PublicIpSku
    )

    $levels = @(@(
            @{ Label = '网卡 NSG'; Id = $NicNsgId },
            @{ Label = '子网 NSG'; Id = $SubnetNsgId }
        ) | Where-Object { $_.Id })

    if ($levels.Count -eq 0) {
        if ($PublicIpSku -ieq 'Basic') {
            return [PSCustomObject]@{ Exposure = New-Exposure $script:StatusOpen 'Basic SKU 公网 IP 且网卡和子网都没有 NSG，所有端口对公网开放'; Rules = ''; Ports = '所有端口' }
        }
        return [PSCustomObject]@{ Exposure = New-Exposure $script:StatusClosed 'Standard SKU 公网 IP 且没有 NSG，默认拒绝所有入站'; Rules = ''; Ports = '' }
    }

    $ranks = @()
    $reasons = @()
    $ruleTexts = @()
    $portTexts = @()
    foreach ($level in $levels) {
        $nsgName = Get-ResourceNameFromId $level.Id
        $rules = @($script:NsgRules[(Get-Key $level.Id)] | Where-Object { $_ })
        $rank = 0
        foreach ($rule in ($rules | Sort-Object priority)) {
            $sources = @(Get-RuleSources $rule)
            $classes = @($sources | ForEach-Object { Get-SourceClass $_ })
            $ruleRank = if ($classes -contains 'open') { 2 } elseif ($classes -contains 'restricted') { 1 } else { 0 }
            if ($ruleRank -gt 0) {
                $ruleTexts += "$nsgName/$($rule.ruleName)($($rule.priority)) $($rule.protocol):$(Get-RulePorts $rule) 来源 $($sources -join ',')"
                $portTexts += "$($rule.protocol):$(Get-RulePorts $rule)$(if ($ruleRank -eq 1) { '（限来源）' })"
            }
            $rank = [math]::Max($rank, $ruleRank)
        }
        $ranks += $rank
        $reasons += "$($level.Label) $nsgName：$(Get-StatusFromRank $rank)"
    }
    $combined = ($ranks | Measure-Object -Minimum).Minimum
    [PSCustomObject]@{
        Exposure = New-Exposure (Get-StatusFromRank $combined) (($reasons -join '；') + '（按 NSG 允许规则估算，未计算优先级更高的拒绝规则）')
        Rules = Join-Text -Items $ruleTexts
        Ports = Join-Text -Items $portTexts
    }
}

#endregion

#region Resource Graph queries

$script:Queries = [ordered]@{
    PublicIps = @"
Resources
| where type =~ 'microsoft.network/publicipaddresses'
| project id, name, location, resourceGroup, subscriptionId, tags, zones,
    skuName = tostring(sku.name), skuTier = tostring(sku.tier),
    ipAddress = tostring(properties.ipAddress), allocation = tostring(properties.publicIPAllocationMethod),
    ipVersion = tostring(properties.publicIPAddressVersion), fqdn = tostring(properties.dnsSettings.fqdn),
    ipConfigId = tostring(properties.ipConfiguration.id), natGatewayId = tostring(properties.natGateway.id),
    prefixId = tostring(properties.publicIPPrefix.id), ddosMode = tostring(properties.ddosSettings.protectionMode)
| order by id asc
"@
    PublicIpPrefixes = @"
Resources
| where type =~ 'microsoft.network/publicipprefixes'
| project id, name, location, resourceGroup, subscriptionId, tags, zones, skuName = tostring(sku.name),
    ipPrefix = tostring(properties.ipPrefix), ipVersion = tostring(properties.publicIPAddressVersion),
    ipCount = array_length(properties.publicIPAddresses), natGatewayId = tostring(properties.natGateway.id)
| order by id asc
"@
    NicIpConfigs = @"
Resources
| where type =~ 'microsoft.network/networkinterfaces'
| mv-expand ipc = properties.ipConfigurations limit 400
| project nicId = id, nicName = name, resourceGroup, subscriptionId,
    vmId = tostring(properties.virtualMachine.id), nsgId = tostring(properties.networkSecurityGroup.id),
    ipcId = tostring(ipc.id), subnetId = tostring(ipc.properties.subnet.id),
    privateIp = tostring(ipc.properties.privateIPAddress), pipId = tostring(ipc.properties.publicIPAddress.id)
| order by ipcId asc
"@
    SubnetNsgs = @"
Resources
| where type =~ 'microsoft.network/virtualnetworks'
| mv-expand subnet = properties.subnets limit 400
| project subnetId = tostring(subnet.id), nsgId = tostring(subnet.properties.networkSecurityGroup.id)
| where isnotempty(nsgId)
| order by subnetId asc
"@
    NsgRules = @"
Resources
| where type =~ 'microsoft.network/networksecuritygroups'
| mv-expand rule = properties.securityRules limit 1000
| where tostring(rule.properties.direction) =~ 'Inbound' and tostring(rule.properties.access) =~ 'Allow'
| project nsgId = id, ruleName = tostring(rule.name), priority = toint(rule.properties.priority),
    protocol = tostring(rule.properties.protocol), source = tostring(rule.properties.sourceAddressPrefix),
    sources = rule.properties.sourceAddressPrefixes, port = tostring(rule.properties.destinationPortRange),
    ports = rule.properties.destinationPortRanges
| order by nsgId asc, priority asc
"@
    LoadBalancers = @"
Resources
| where type =~ 'microsoft.network/loadbalancers'
| where tostring(properties.frontendIPConfigurations) contains 'publicIPAddresses'
| project id, name, resourceGroup, subscriptionId, skuName = tostring(sku.name),
    rules = properties.loadBalancingRules, natRules = properties.inboundNatRules,
    outboundRules = properties.outboundRules, pools = properties.backendAddressPools
| order by id asc
"@
    ApplicationGateways = @"
Resources
| where type =~ 'microsoft.network/applicationgateways'
| project id, name, resourceGroup, subscriptionId, skuName = tostring(properties.sku.name), skuTier = tostring(properties.sku.tier),
    wafEnabled = tobool(properties.webApplicationFirewallConfiguration.enabled),
    wafMode = tostring(properties.webApplicationFirewallConfiguration.firewallMode),
    firewallPolicyId = tostring(properties.firewallPolicy.id), frontendPorts = properties.frontendPorts,
    listeners = properties.httpListeners, pools = properties.backendAddressPools
| order by id asc
"@
    VirtualNetworkGateways = @"
Resources
| where type =~ 'microsoft.network/virtualnetworkgateways'
| project id, name, gatewayType = tostring(properties.gatewayType), vpnType = tostring(properties.vpnType),
    skuName = tostring(properties.sku.name)
| order by id asc
"@
    AksClusters = @"
Resources
| where type =~ 'microsoft.containerservice/managedclusters'
| project id, name, location, resourceGroup, subscriptionId, tags,
    nodeResourceGroup = tostring(properties.nodeResourceGroup), fqdn = tostring(properties.fqdn),
    privateFqdn = tostring(properties.privateFQDN), privateCluster = tobool(properties.apiServerAccessProfile.enablePrivateCluster),
    authorizedRanges = properties.apiServerAccessProfile.authorizedIPRanges, outboundType = tostring(properties.networkProfile.outboundType),
    powerState = tostring(properties.powerState.code), kubernetesVersion = tostring(properties.kubernetesVersion)
| order by id asc
"@
    ApiManagement = @"
Resources
| where type =~ 'microsoft.apimanagement/service'
| project id, name, location, resourceGroup, subscriptionId, tags, skuName = tostring(sku.name),
    vnetType = tostring(properties.virtualNetworkType), publicNetworkAccess = tostring(properties.publicNetworkAccess),
    publicIps = properties.publicIPAddresses, privateIps = properties.privateIPAddresses,
    gatewayUrl = tostring(properties.gatewayUrl), publicIpId = tostring(properties.publicIpAddressId),
    platformVersion = tostring(properties.platformVersion), privateEndpoints = array_length(properties.privateEndpointConnections),
    hostnameConfigurations = properties.hostnameConfigurations, additionalLocations = properties.additionalLocations,
    portalUrls = pack_array(tostring(properties.developerPortalUrl), tostring(properties.portalUrl), tostring(properties.managementApiUrl), tostring(properties.scmUrl))
| order by id asc
"@
    AppServiceEnvironments = @"
Resources
| where type =~ 'microsoft.web/hostingenvironments'
| project id, name, location, resourceGroup, subscriptionId, tags, kind,
    ilbMode = tostring(properties.internalLoadBalancingMode), dnsSuffix = tostring(properties.dnsSuffix)
| order by id asc
"@
    WebApps = @"
Resources
| where type in~ ('microsoft.web/sites', 'microsoft.web/sites/slots')
| project id, name, type, location, resourceGroup, subscriptionId, tags, kind,
    state = tostring(properties.state), defaultHostName = tostring(properties.defaultHostName),
    hostNames = properties.hostNames, enabledHostNames = properties.enabledHostNames, publicNetworkAccess = tostring(properties.publicNetworkAccess),
    inboundIp = tostring(properties.inboundIpAddress), possibleInboundIps = tostring(properties.possibleInboundIpAddresses),
    outboundIps = tostring(properties.outboundIpAddresses),
    possibleOutboundIps = tostring(properties.possibleOutboundIpAddresses),
    aseId = tostring(properties.hostingEnvironmentProfile.id), vnetSubnetId = tostring(properties.virtualNetworkSubnetId),
    privateEndpoints = array_length(properties.privateEndpointConnections), httpsOnly = tobool(properties.httpsOnly)
| order by id asc
"@
    StorageAccounts = @"
Resources
| where type =~ 'microsoft.storage/storageaccounts'
| project id, name, location, resourceGroup, subscriptionId, tags, kind, skuName = tostring(sku.name),
    publicNetworkAccess = tostring(properties.publicNetworkAccess), defaultAction = tostring(properties.networkAcls.defaultAction),
    ipRules = properties.networkAcls.ipRules, vnetRules = properties.networkAcls.virtualNetworkRules,
    resourceRules = properties.networkAcls.resourceAccessRules, bypass = tostring(properties.networkAcls.bypass),
    endpoints = properties.primaryEndpoints, secondaryEndpoints = properties.secondaryEndpoints, allowBlobPublicAccess = tobool(properties.allowBlobPublicAccess),
    privateEndpoints = array_length(properties.privateEndpointConnections)
| order by id asc
"@
    KeyVaults = @"
Resources
| where type =~ 'microsoft.keyvault/vaults'
| project id, name, location, resourceGroup, subscriptionId, tags, skuName = tostring(properties.sku.name),
    publicNetworkAccess = tostring(properties.publicNetworkAccess), defaultAction = tostring(properties.networkAcls.defaultAction),
    ipRules = properties.networkAcls.ipRules, vnetRules = properties.networkAcls.virtualNetworkRules,
    endpoint = tostring(properties.vaultUri), privateEndpoints = array_length(properties.privateEndpointConnections)
| order by id asc
"@
    CognitiveServices = @"
Resources
| where type =~ 'microsoft.cognitiveservices/accounts'
| project id, name, location, resourceGroup, subscriptionId, tags, kind, skuName = tostring(sku.name),
    publicNetworkAccess = tostring(properties.publicNetworkAccess), defaultAction = tostring(properties.networkAcls.defaultAction),
    ipRules = properties.networkAcls.ipRules, vnetRules = properties.networkAcls.virtualNetworkRules,
    endpoint = tostring(properties.endpoint), privateEndpoints = array_length(properties.privateEndpointConnections)
| order by id asc
"@
    CosmosDb = @"
Resources
| where type =~ 'microsoft.documentdb/databaseaccounts'
| project id, name, location, resourceGroup, subscriptionId, tags, kind,
    publicNetworkAccess = tostring(properties.publicNetworkAccess), ipRules = properties.ipRules,
    vnetFilter = tobool(properties.isVirtualNetworkFilterEnabled), vnetRules = properties.virtualNetworkRules,
    endpoint = tostring(properties.documentEndpoint), privateEndpoints = array_length(properties.privateEndpointConnections),
    locations = properties.locations, capabilities = properties.capabilities
| order by id asc
"@
    SearchServices = @"
Resources
| where type =~ 'microsoft.search/searchservices'
| project id, name, location, resourceGroup, subscriptionId, tags, skuName = tostring(sku.name),
    publicNetworkAccess = tostring(properties.publicNetworkAccess), ipRules = properties.networkRuleSet.ipRules,
    endpoint = tostring(properties.endpoint), privateEndpoints = array_length(properties.privateEndpointConnections)
| order by id asc
"@
    SqlServers = @"
Resources
| where type =~ 'microsoft.sql/servers'
| project id, name, location, resourceGroup, subscriptionId, tags, kind,
    publicNetworkAccess = tostring(properties.publicNetworkAccess), endpoint = tostring(properties.fullyQualifiedDomainName),
    privateEndpoints = array_length(properties.privateEndpointConnections)
| order by id asc
"@
    SqlManagedInstances = @"
Resources
| where type =~ 'microsoft.sql/managedinstances'
| project id, name, location, resourceGroup, subscriptionId, tags, skuName = tostring(sku.name),
    publicDataEndpoint = tobool(properties.publicDataEndpointEnabled), endpoint = tostring(properties.fullyQualifiedDomainName),
    dnsZone = tostring(properties.dnsZone), privateEndpoints = array_length(properties.privateEndpointConnections)
| order by id asc
"@
    Redis = @"
Resources
| where type =~ 'microsoft.cache/redis'
| project id, name, location, resourceGroup, subscriptionId, tags, skuName = tostring(properties.sku.name),
    publicNetworkAccess = tostring(properties.publicNetworkAccess), subnetId = tostring(properties.subnetId),
    endpoint = tostring(properties.hostName), nonSslPort = tobool(properties.enableNonSslPort),
    privateEndpoints = array_length(properties.privateEndpointConnections)
| order by id asc
"@
    MessagingNamespaces = @"
Resources
| where type in~ ('microsoft.eventhub/namespaces', 'microsoft.servicebus/namespaces')
| project id, name, type, location, resourceGroup, subscriptionId, tags, skuName = tostring(sku.name),
    publicNetworkAccess = tostring(properties.publicNetworkAccess), endpoint = tostring(properties.serviceBusEndpoint),
    privateEndpoints = array_length(properties.privateEndpointConnections)
| order by id asc
"@
    MachineLearning = @"
Resources
| where type =~ 'microsoft.machinelearningservices/workspaces'
| project id, name, location, resourceGroup, subscriptionId, tags, kind,
    publicNetworkAccess = tostring(properties.publicNetworkAccess), ipAllowlist = properties.ipAllowlist,
    allowPublicBehindVnet = tobool(properties.allowPublicAccessWhenBehindVnet), endpoint = tostring(properties.discoveryUrl),
    workspaceId = tostring(properties.workspaceId), privateEndpoints = array_length(properties.privateEndpointConnections)
| order by id asc
"@
    ContainerRegistries = @"
Resources
| where type =~ 'microsoft.containerregistry/registries'
| project id, name, location, resourceGroup, subscriptionId, tags, skuName = tostring(sku.name),
    publicNetworkAccess = tostring(properties.publicNetworkAccess), defaultAction = tostring(properties.networkRuleSet.defaultAction),
    ipRules = properties.networkRuleSet.ipRules, endpoint = tostring(properties.loginServer),
    dataEndpoints = properties.dataEndpointHostNames, privateEndpoints = array_length(properties.privateEndpointConnections)
| order by id asc
"@
    FlexibleServers = @"
Resources
| where type in~ ('microsoft.dbformysql/flexibleservers', 'microsoft.dbforpostgresql/flexibleservers')
| project id, name, type, location, resourceGroup, subscriptionId, tags, skuName = tostring(sku.name),
    publicNetworkAccess = tostring(properties.network.publicNetworkAccess), delegatedSubnetId = tostring(properties.network.delegatedSubnetResourceId),
    endpoint = tostring(properties.fullyQualifiedDomainName), privateEndpoints = array_length(properties.privateEndpointConnections)
| order by id asc
"@
    ContainerGroups = @"
Resources
| where type =~ 'microsoft.containerinstance/containergroups'
| project id, name, location, resourceGroup, subscriptionId, tags,
    ipType = tostring(properties.ipAddress.type), ip = tostring(properties.ipAddress.ip),
    endpoint = tostring(properties.ipAddress.fqdn), ports = properties.ipAddress.ports
| order by id asc
"@
    OtherPublicNetworkAccess = @"
Resources
| where array_length(split(type, '/')) == 2
| extend pna = tostring(coalesce(properties.publicNetworkAccess, properties.networkAcls.publicNetworkAccess, properties.networkACLs.publicNetworkAccess))
| extend pnaIngestion = tostring(properties.publicNetworkAccessForIngestion), pnaQuery = tostring(properties.publicNetworkAccessForQuery)
| where isnotempty(pna) or isnotempty(pnaIngestion) or isnotempty(pnaQuery)
    or type in~ ('microsoft.notificationhubs/namespaces', 'microsoft.relay/namespaces', 'microsoft.signalrservice/signalr',
        'microsoft.signalrservice/webpubsub', 'microsoft.devices/iothubs', 'microsoft.eventgrid/topics', 'microsoft.eventgrid/domains',
        'microsoft.eventgrid/namespaces', 'microsoft.web/staticsites', 'microsoft.kusto/clusters', 'microsoft.appconfiguration/configurationstores',
        'microsoft.insights/datacollectionendpoints', 'microsoft.dashboard/grafana', 'microsoft.purview/accounts', 'microsoft.keyvault/managedhsms')
| where type !in~ ('microsoft.containerservice/managedclusters', 'microsoft.apimanagement/service', 'microsoft.web/sites',
    'microsoft.web/hostingenvironments', 'microsoft.storage/storageaccounts', 'microsoft.keyvault/vaults',
    'microsoft.cognitiveservices/accounts', 'microsoft.documentdb/databaseaccounts', 'microsoft.search/searchservices',
    'microsoft.sql/servers', 'microsoft.sql/managedinstances', 'microsoft.cache/redis', 'microsoft.eventhub/namespaces',
    'microsoft.servicebus/namespaces', 'microsoft.machinelearningservices/workspaces', 'microsoft.containerregistry/registries',
    'microsoft.dbformysql/flexibleservers', 'microsoft.dbforpostgresql/flexibleservers', 'microsoft.containerinstance/containergroups',
    'microsoft.dbformysql/servers', 'microsoft.dbforpostgresql/servers', 'microsoft.dbformariadb/servers',
    'microsoft.app/managedenvironments', 'microsoft.app/containerapps', 'microsoft.synapse/workspaces', 'microsoft.databricks/workspaces',
    'microsoft.batch/batchaccounts', 'microsoft.hdinsight/clusters', 'microsoft.appplatform/spring',
    'microsoft.operationalinsights/workspaces', 'microsoft.insights/components',
    'microsoft.compute/disks', 'microsoft.compute/snapshots', 'microsoft.compute/diskaccesses')
| project id, name, type, location, resourceGroup, subscriptionId, tags, kind, skuName = tostring(sku.name),
    publicNetworkAccess = pna, privateEndpoints = array_length(properties.privateEndpointConnections),
    networkAcls = coalesce(properties.networkAcls, properties.networkACLs), networkRuleSet = properties.networkRuleSet,
    networkRuleSets = properties.networkRuleSets, inboundIpRules = properties.inboundIpRules, ipFilterRules = properties.ipFilterRules,
    ipRules = properties.ipRules, state = tostring(coalesce(properties.state, properties.provisioningState)),
    endpoints = pack_array(tostring(properties.endpoint), tostring(properties.hostName), tostring(properties.hostname),
        tostring(properties.defaultHostname), tostring(properties.uri), tostring(properties.dataIngestionUri), tostring(properties.serviceBusEndpoint),
        tostring(properties.hsmUri), tostring(properties.logsIngestion.endpoint), tostring(properties.configurationAccess.endpoint),
        tostring(properties.endpoints['catalog']), tostring(properties.endpoints['scan']), tostring(properties.endpoints['guardian'])),
    customDomains = properties.customDomains
| order by id asc
"@
    AzureMonitor = @"
Resources
| where type in~ ('microsoft.operationalinsights/workspaces', 'microsoft.insights/components')
| project id, name, type, location, resourceGroup, subscriptionId, tags,
    pnaIngestion = tostring(properties.publicNetworkAccessForIngestion), pnaQuery = tostring(properties.publicNetworkAccessForQuery),
    customerId = tostring(properties.customerId), connectionString = tostring(properties.ConnectionString)
| order by id asc
"@
    SingleServers = @"
Resources
| where type in~ ('microsoft.dbformysql/servers', 'microsoft.dbforpostgresql/servers', 'microsoft.dbformariadb/servers')
| project id, name, type, location, resourceGroup, subscriptionId, tags, skuName = tostring(sku.name),
    publicNetworkAccess = tostring(properties.publicNetworkAccess), endpoint = tostring(properties.fullyQualifiedDomainName),
    privateEndpoints = array_length(properties.privateEndpointConnections)
| order by id asc
"@
    ManagedResourceGroups = @"
ResourceContainers
| where type =~ 'microsoft.resources/subscriptions/resourcegroups' and isnotempty(managedBy)
| project subscriptionId, name, managedBy
| order by subscriptionId asc, name asc
"@
    ScaleSets = @"
Resources
| where type =~ 'microsoft.compute/virtualmachinescalesets'
| where tostring(properties.virtualMachineProfile.networkProfile.networkInterfaceConfigurations) contains 'publicIPAddressConfiguration'
| project id, name, location, resourceGroup, subscriptionId, tags, capacity = toint(sku.capacity),
    orchestrationMode = tostring(properties.orchestrationMode), nicConfigs = properties.virtualMachineProfile.networkProfile.networkInterfaceConfigurations
| order by id asc
"@
    AzureFirewalls = @"
Resources
| where type =~ 'microsoft.network/azurefirewalls'
| project id, name, location, resourceGroup, subscriptionId, tags, skuName = tostring(properties.sku.name), skuTier = tostring(properties.sku.tier),
    policyId = tostring(properties.firewallPolicy.id), virtualHubId = tostring(properties.virtualHub.id),
    hubPublicIps = properties.hubIPAddresses.publicIPs.addresses, natRuleCollections = properties.natRuleCollections,
    ipConfigurations = properties.ipConfigurations, mgmtIpConfigId = tostring(properties.managementIpConfiguration.id)
| order by id asc
"@
    VwanVpnGateways = @"
Resources
| where type in~ ('microsoft.network/vpngateways', 'microsoft.network/p2svpngateways')
| project id, name, type, location, resourceGroup, subscriptionId, tags, virtualHubId = tostring(properties.virtualHub.id),
    ipConfigurations = properties.ipConfigurations, bgpPeeringAddresses = properties.bgpSettings.bgpPeeringAddresses,
    p2sConfigurations = properties.p2SConnectionConfigurations
| order by id asc
"@
    ContainerAppEnvironments = @"
Resources
| where type =~ 'microsoft.app/managedenvironments'
| project id, name, location, resourceGroup, subscriptionId, tags, staticIp = tostring(properties.staticIp),
    defaultDomain = tostring(properties.defaultDomain), internal = tobool(properties.vnetConfiguration.internal),
    publicNetworkAccess = tostring(properties.publicNetworkAccess), infrastructureResourceGroup = tostring(properties.infrastructureResourceGroup),
    privateEndpoints = array_length(properties.privateEndpointConnections)
| order by id asc
"@
    ContainerApps = @"
Resources
| where type =~ 'microsoft.app/containerapps'
| project id, name, location, resourceGroup, subscriptionId, tags,
    environmentId = tostring(coalesce(properties.managedEnvironmentId, properties.environmentId)), ingress = properties.configuration.ingress,
    outboundIps = properties.outboundIpAddresses, runningStatus = tostring(properties.runningStatus)
| order by id asc
"@
    LogicApps = @"
Resources
| where type =~ 'microsoft.logic/workflows'
| project id, name, location, resourceGroup, subscriptionId, tags, state = tostring(properties.state),
    endpoint = tostring(properties.accessEndpoint), triggerAcl = properties.accessControl.triggers,
    triggers = properties.definition.triggers, integrationAccountId = tostring(properties.integrationServiceEnvironment.id)
| order by id asc
"@
    Synapse = @"
Resources
| where type =~ 'microsoft.synapse/workspaces'
| project id, name, location, resourceGroup, subscriptionId, tags, publicNetworkAccess = tostring(properties.publicNetworkAccess),
    endpoints = properties.connectivityEndpoints, managedVnet = tostring(properties.managedVirtualNetwork),
    managedResourceGroup = tostring(properties.managedResourceGroupName), privateEndpoints = array_length(properties.privateEndpointConnections)
| order by id asc
"@
    Databricks = @"
Resources
| where type =~ 'microsoft.databricks/workspaces'
| project id, name, location, resourceGroup, subscriptionId, tags, skuName = tostring(sku.name),
    publicNetworkAccess = tostring(properties.publicNetworkAccess), endpoint = tostring(properties.workspaceUrl),
    noPublicIp = tobool(properties.parameters.enableNoPublicIp.value), customVnet = tostring(properties.parameters.customVirtualNetworkId.value),
    managedResourceGroupId = tostring(properties.managedResourceGroupId), requiredNsgRules = tostring(properties.requiredNsgRules),
    privateEndpoints = array_length(properties.privateEndpointConnections)
| order by id asc
"@
    HdInsight = @"
Resources
| where type =~ 'microsoft.hdinsight/clusters'
| project id, name, location, resourceGroup, subscriptionId, tags, clusterKind = tostring(properties.clusterDefinition.kind),
    endpoints = properties.connectivityEndpoints, privateLink = tostring(properties.networkProperties.privateLink),
    connection = tostring(properties.networkProperties.resourceProviderConnection), state = tostring(properties.clusterState)
| order by id asc
"@
    ServiceFabric = @"
Resources
| where type in~ ('microsoft.servicefabric/clusters', 'microsoft.servicefabric/managedclusters')
| project id, name, type, location, resourceGroup, subscriptionId, tags, skuName = tostring(sku.name),
    managementEndpoint = tostring(properties.managementEndpoint), fqdn = tostring(properties.fqdn),
    ipv4Address = tostring(properties.ipv4Address), ipv6Address = tostring(properties.ipv6Address),
    allowRdpAccess = tobool(properties.allowRdpAccess), loadBalancingRules = properties.loadBalancingRules,
    clientConnectionPort = tostring(properties.clientConnectionPort), httpGatewayConnectionPort = tostring(properties.httpGatewayConnectionPort)
| order by id asc
"@
    BatchAccounts = @"
Resources
| where type =~ 'microsoft.batch/batchaccounts'
| project id, name, location, resourceGroup, subscriptionId, tags, endpoint = tostring(properties.accountEndpoint),
    publicNetworkAccess = tostring(properties.publicNetworkAccess), accountAccess = properties.networkProfile.accountAccess,
    poolAllocationMode = tostring(properties.poolAllocationMode), privateEndpoints = array_length(properties.privateEndpointConnections)
| order by id asc
"@
    SpringServices = @"
Resources
| where type =~ 'microsoft.appplatform/spring'
| project id, name, location, resourceGroup, subscriptionId, tags, skuName = tostring(sku.name),
    vnet = tostring(properties.networkProfile.serviceRuntimeSubnetId), outboundIps = properties.networkProfile.outboundIPs.publicIPs
| order by id asc
"@
    CloudServices = @"
Resources
| where type in~ ('microsoft.compute/cloudservices', 'microsoft.classiccompute/domainnames', 'microsoft.classicnetwork/reservedips', 'microsoft.classiccompute/virtualmachines')
| project id, name, type, location, resourceGroup, subscriptionId, tags,
    lbConfigs = properties.networkProfile.loadBalancerConfigurations, hostName = tostring(properties.hostName),
    ipAddress = tostring(properties.ipAddress), instanceView = properties.instanceView, networkProfile = properties.networkProfile
| order by id asc
"@
    TrafficManagerProfiles = @"
Resources
| where type =~ 'microsoft.network/trafficmanagerprofiles'
| project id, name, location, resourceGroup, subscriptionId, tags,
    profileStatus = tostring(properties.profileStatus), routingMethod = tostring(properties.trafficRoutingMethod),
    endpoint = tostring(properties.dnsConfig.fqdn), endpoints = properties.endpoints
| order by id asc
"@
    CdnEndpoints = @"
Resources
| where type in~ ('microsoft.cdn/profiles/endpoints', 'microsoft.cdn/profiles/afdendpoints')
| project id, name, type, location, resourceGroup, subscriptionId, tags,
    endpoint = tostring(properties.hostName), state = tostring(properties.resourceState),
    enabledState = tostring(properties.enabledState), origins = properties.origins
| order by id asc
"@
    DnsZones = @"
Resources
| where type =~ 'microsoft.network/dnszones'
| project id, name, resourceGroup, subscriptionId, recordSets = toint(properties.numberOfRecordSets)
| order by id asc
"@
}

#endregion

#region Public IP ownership

function Get-BackendTargetName {
    param([string] $IpConfigId)

    if ($IpConfigId -match '/virtualMachineScaleSets/([^/]+)/') {
        return "VMSS:$($Matches[1])"
    }
    $nicId = Get-ParentResourceId $IpConfigId
    $nic = $script:NicById[(Get-Key $nicId)]
    if ($nic -and $nic.vmId) {
        return "VM:$(Get-ResourceNameFromId $nic.vmId)"
    }
    "NIC:$(Get-ResourceNameFromId $nicId)"
}

function Get-LoadBalancerFrontendInfo {
    param(
        [object] $LoadBalancer,
        [string] $FrontendId
    )

    $key = Get-Key $FrontendId
    $ports = [System.Collections.Generic.List[string]]::new()
    $poolIds = [System.Collections.Generic.List[string]]::new()
    $backends = [System.Collections.Generic.List[string]]::new()
    foreach ($rule in @(Get-Array $LoadBalancer 'rules')) {
        $p = Get-Value $rule 'properties'
        if ((Get-Key (Get-Value $p 'frontendIPConfiguration', 'id')) -ne $key) { continue }
        $frontendPort = "$(Get-Value $p 'frontendPort')"
        $protocol = Get-Value $p 'protocol'
        $ports.Add($(if ($frontendPort -eq '0') { "$protocol 所有端口(HA)" } else { "$protocol $frontendPort→$(Get-Value $p 'backendPort')" }))
        foreach ($poolId in @(@(Get-Value $p 'backendAddressPool', 'id') + @(Get-Array $p 'backendAddressPools' | ForEach-Object { Get-Value $_ 'id' }))) {
            if ($poolId) { $poolIds.Add((Get-Key $poolId)) }
        }
    }
    foreach ($rule in @(Get-Array $LoadBalancer 'natRules')) {
        $p = Get-Value $rule 'properties'
        if ((Get-Key (Get-Value $p 'frontendIPConfiguration', 'id')) -ne $key) { continue }
        $frontendPort = "$(Get-Value $p 'frontendPort')"
        if (-not $frontendPort -or $frontendPort -eq '0') {
            $frontendPort = "$(Get-Value $p 'frontendPortRangeStart')-$(Get-Value $p 'frontendPortRangeEnd')"
        }
        $ports.Add("NAT $(Get-Value $p 'protocol') $frontendPort→$(Get-Value $p 'backendPort')")
        $backendIpConfigId = Get-Value $p 'backendIPConfiguration', 'id'
        if ($backendIpConfigId) { $backends.Add((Get-BackendTargetName $backendIpConfigId)) }
        $poolId = Get-Value $p 'backendAddressPool', 'id'
        if ($poolId) { $poolIds.Add((Get-Key $poolId)) }
    }
    $outboundCount = 0
    foreach ($rule in @(Get-Array $LoadBalancer 'outboundRules')) {
        $frontendKeys = @(Get-Array $rule 'properties', 'frontendIPConfigurations' | ForEach-Object { Get-Key (Get-Value $_ 'id') })
        if ($frontendKeys -contains $key) { $outboundCount++ }
    }
    foreach ($pool in @(Get-Array $LoadBalancer 'pools')) {
        if (-not $poolIds.Contains((Get-Key (Get-Value $pool 'id')))) { continue }
        foreach ($ipConfig in @(Get-Array $pool 'properties', 'backendIPConfigurations')) {
            $backends.Add((Get-BackendTargetName (Get-Value $ipConfig 'id')))
        }
        foreach ($address in @(Get-Array $pool 'properties', 'loadBalancerBackendAddresses')) {
            $ip = Get-Value $address 'properties', 'ipAddress'
            if ($ip) { $backends.Add("IP:$ip") }
        }
    }
    [PSCustomObject]@{
        Ports = Join-Text -Items $ports.ToArray()
        InboundCount = $ports.Count
        OutboundCount = $outboundCount
        Backends = Join-Text -Items $backends.ToArray() -Max 30
    }
}

function Get-AppGatewayFrontendInfo {
    param(
        [object] $Gateway,
        [string] $FrontendId
    )

    $key = Get-Key $FrontendId
    $portMap = @{}
    foreach ($frontendPort in @(Get-Array $Gateway 'frontendPorts')) {
        $portMap[(Get-Key (Get-Value $frontendPort 'id'))] = Get-Value $frontendPort 'properties', 'port'
    }
    $listeners = @(foreach ($listener in @(Get-Array $Gateway 'listeners')) {
            $p = Get-Value $listener 'properties'
            if ((Get-Key (Get-Value $p 'frontendIPConfiguration', 'id')) -ne $key) { continue }
            $port = $portMap[(Get-Key (Get-Value $p 'frontendPort', 'id'))]
            $hosts = @(@(Get-Value $p 'hostName') + @(Get-Array $p 'hostNames')) | Where-Object { $_ }
            "$(Get-Value $p 'protocol'):$port$(if ($hosts) { ' ' + ($hosts -join ',') })"
        })
    $backends = @(foreach ($pool in @(Get-Array $Gateway 'pools')) {
            foreach ($address in @(Get-Array $pool 'properties', 'backendAddresses')) {
                $target = Get-Value $address 'fqdn'
                if (-not $target) { $target = Get-Value $address 'ipAddress' }
                if ($target) { "$(Get-Value $pool 'name'):$target" }
            }
        })
    $waf = if ($Gateway.skuTier -match 'WAF') {
        if ($Gateway.firewallPolicyId) { "WAF 策略 $(Get-ResourceNameFromId $Gateway.firewallPolicyId)" }
        elseif ($Gateway.wafEnabled) { "WAF 已启用（$($Gateway.wafMode)）" }
        else { 'WAF SKU，但 WAF 未启用' }
    }
    else { '无 WAF' }
    [PSCustomObject]@{
        Listeners = Join-Text -Items $listeners
        ListenerCount = $listeners.Count
        Backends = Join-Text -Items $backends -Max 30
        Waf = $waf
    }
}

function New-PublicIpRow {
    param(
        [object] $Pip,
        [hashtable] $Fields
    )

    $status = $Fields.Status
    [PSCustomObject][ordered]@{
        订阅名称 = Get-SubscriptionName $Pip.subscriptionId
        订阅ID = $Pip.subscriptionId
        资源组 = $Pip.resourceGroup
        'Public IP名称' = $Pip.name
        IP来源 = if ($Fields.ContainsKey('IpSource') -and $Fields.IpSource) { $Fields.IpSource } elseif ($Fields.ServiceType -eq 'Public IP前缀') { 'Public IP前缀' } else { 'Public IP资源' }
        IP地址 = $Fields.IpAddress
        IP版本 = $Fields.IpVersion
        SKU = $Pip.skuName
        分配方式 = $Fields.Allocation
        可用区 = Join-Text -Items @(Get-Array $Pip 'zones')
        DNS名称 = $Fields.Fqdn
        服务类型 = $Fields.ServiceType
        关联资源类型 = $Fields.OwnerType
        关联资源名称 = $Fields.OwnerName
        关联资源组 = $Fields.OwnerResourceGroup
        所属服务 = $Fields.OwnerService
        公网状态 = $status
        是否公网可访问 = Get-ExposureFlag $status
        判断依据 = $Fields.Reason
        开放端口或监听 = $Fields.Ports
        后端目标 = $Fields.Backends
        NSG放通规则 = $Fields.NsgRules
        WAF = $Fields.Waf
        DDoS保护 = $Fields.Ddos
        'Public IP前缀' = $Fields.Prefix
        位置 = $Pip.location
        标签 = Format-Tags $Pip.tags
        'Public IP资源ID' = $Pip.id
        关联资源ID = $Fields.OwnerId
    }
}

function Get-AksForResourceGroup {
    param(
        [string] $SubscriptionId,
        [string] $ResourceGroup
    )

    $script:AksByNodeResourceGroup["$(Get-Key $SubscriptionId)|$(Get-Key $ResourceGroup)"]
}

function Get-ManagedOwner {
    param(
        [string] $SubscriptionId,
        [string] $ResourceGroup
    )

    $ownerId = $script:ManagedRgOwner["$(Get-Key $SubscriptionId)|$(Get-Key $ResourceGroup)"]
    if (-not $ownerId) { return $null }
    $type = Get-ResourceTypeFromId "$ownerId/"
    if (-not $type -and $ownerId -match '/providers/([^/]+/[^/]+)$') { $type = $Matches[1].ToLowerInvariant() }
    $label = switch -Wildcard ($type) {
        'microsoft.containerservice/*' { 'AKS集群' }
        'microsoft.databricks/*' { 'Databricks' }
        'microsoft.synapse/*' { 'Synapse' }
        'microsoft.solutions/*' { '托管应用' }
        'microsoft.redhatopenshift/*' { 'ARO' }
        'microsoft.machinelearningservices/*' { 'ML Workspace' }
        'microsoft.app/*' { 'Container Apps环境' }
        'microsoft.hdinsight/*' { 'HDInsight' }
        'microsoft.servicefabric/*' { 'Service Fabric' }
        'microsoft.web/*' { 'App Service' }
        default { if ($type) { "托管：$type" } else { '托管资源组' } }
    }
    [PSCustomObject]@{ Id = $ownerId; Name = Get-ResourceNameFromId $ownerId; Label = $label; Text = "$label $(Get-ResourceNameFromId $ownerId)（托管资源组 $ResourceGroup）" }
}

function Get-FirewallPolicyDnatRules {
    param(
        [string] $PolicyId,
        [object] $Firewall,
        [int] $Depth = 0
    )

    if (-not $PolicyId -or $Depth -gt 5) { return @() }
    $key = Get-Key $PolicyId
    if ($script:FirewallPolicyRules.ContainsKey($key)) { return $script:FirewallPolicyRules[$key] }
    $context = [PSCustomObject]@{ subscriptionId = ($PolicyId -split '/')[2]; name = Get-ResourceNameFromId $PolicyId }
    $rules = [System.Collections.Generic.List[object]]::new()
    $policy = Get-ResourceSetting -Resource $context -Uri "$($PolicyId)?api-version=2023-09-01" -Step '防火墙策略'
    $basePolicyId = [string] (Get-Value $policy 'properties', 'basePolicy', 'id')
    foreach ($rule in @(Get-FirewallPolicyDnatRules -PolicyId $basePolicyId -Firewall $Firewall -Depth ($Depth + 1))) { $rules.Add($rule) }
    $groups = Get-ResourceSetting -Resource $context -Uri "$PolicyId/ruleCollectionGroups?api-version=2023-09-01" -Step '防火墙策略规则' -List
    foreach ($group in @($groups)) {
        foreach ($collection in @(Get-Array $group 'properties', 'ruleCollections')) {
            if ((Get-Value $collection 'ruleCollectionType') -ne 'FirewallPolicyNatRuleCollection') { continue }
            foreach ($rule in @(Get-Array $collection 'rules')) {
                $rules.Add([PSCustomObject]@{
                        Name = "$(Get-Value $group 'name')/$(Get-Value $collection 'name')/$(Get-Value $rule 'name')"
                        Destinations = @(Get-Array $rule 'destinationAddresses')
                        Ports = @(Get-Array $rule 'destinationPorts')
                        Sources = @(@(Get-Array $rule 'sourceAddresses') + @(Get-Array $rule 'sourceIpGroups' | ForEach-Object { "IP组:$(Get-ResourceNameFromId $_)" }))
                        Protocols = @(Get-Array $rule 'ipProtocols')
                        Target = "$(Get-Value $rule 'translatedAddress')$(Get-Value $rule 'translatedFqdn'):$(Get-Value $rule 'translatedPort')"
                    })
            }
        }
    }
    $script:FirewallPolicyRules[$key] = $rules.ToArray()
    $script:FirewallPolicyRules[$key]
}

function Get-FirewallDnatInfo {
    param(
        [object] $Firewall,
        [string] $IpAddress
    )

    $rules = [System.Collections.Generic.List[object]]::new()
    foreach ($collection in @(Get-Array $Firewall 'natRuleCollections')) {
        foreach ($rule in @(Get-Array $collection 'properties', 'rules')) {
            $rules.Add([PSCustomObject]@{
                    Name = "$(Get-Value $collection 'name')/$(Get-Value $rule 'name')"
                    Destinations = @(Get-Array $rule 'destinationAddresses')
                    Ports = @(Get-Array $rule 'destinationPorts')
                    Sources = @(@(Get-Array $rule 'sourceAddresses') + @(Get-Array $rule 'sourceIpGroups' | ForEach-Object { "IP组:$(Get-ResourceNameFromId $_)" }))
                    Protocols = @(Get-Array $rule 'protocols')
                    Target = "$(Get-Value $rule 'translatedAddress')$(Get-Value $rule 'translatedFqdn'):$(Get-Value $rule 'translatedPort')"
                })
        }
    }
    foreach ($rule in @(Get-FirewallPolicyDnatRules -PolicyId $Firewall.policyId -Firewall $Firewall)) { $rules.Add($rule) }

    $matched = @($rules | Where-Object { $IpAddress -and ($_.Destinations -contains $IpAddress -or $_.Destinations -contains '*') })
    $rank = 0
    $texts = foreach ($rule in $matched) {
        $classes = @($rule.Sources | ForEach-Object { if ("$_" -like 'IP组:*') { 'restricted' } else { Get-SourceClass $_ } })
        $ruleRank = if ($classes -contains 'open') { 2 } elseif ($classes -contains 'restricted') { 1 } else { 0 }
        $rank = [math]::Max($rank, $ruleRank)
        "$($rule.Name) $($rule.Protocols -join ',') $($rule.Ports -join ',')→$($rule.Target) 来源 $($rule.Sources -join ',')"
    }
    [PSCustomObject]@{ Rank = $rank; Count = $matched.Count; Rules = Join-Text -Items @($texts) }
}

function Set-FirewallExposure {
    param(
        [hashtable] $Fields,
        [object] $Firewall,
        [string] $IpAddress,
        [switch] $Management
    )

    if ($Management) {
        $Fields.Status = $script:StatusClosed
        $Fields.Reason = '防火墙管理 IP（强制隧道或 Basic SKU 使用），不接收业务流量'
        return
    }
    if (-not $Firewall) {
        $Fields.Status = $script:StatusUnknown
        $Fields.Reason = '找不到防火墙信息，请人工确认'
        return
    }
    $dnat = Get-FirewallDnatInfo -Firewall $Firewall -IpAddress $IpAddress
    $Fields.Ports = $dnat.Rules
    $Fields.OwnerService = "SKU $($Firewall.skuTier)$(if ($Firewall.policyId) { "；策略 $(Get-ResourceNameFromId $Firewall.policyId)" })"
    if ($dnat.Count -eq 0) {
        $Fields.Status = $script:StatusOutboundOnly
        $Fields.Reason = '没有指向此 IP 的 DNAT 规则，入站被防火墙拒绝，只用于出站 SNAT'
    }
    elseif ($dnat.Rank -eq 2) {
        $Fields.Status = $script:StatusOpen
        $Fields.Reason = "有 $($dnat.Count) 条 DNAT 规则，其中有来源为任意地址的规则"
    }
    else {
        $Fields.Status = $script:StatusRestricted
        $Fields.Reason = "有 $($dnat.Count) 条 DNAT 规则，都限制了来源地址"
    }
}

function New-PseudoPip {
    param(
        [object] $Owner,
        [string] $Name,
        [string] $Id,
        [string] $IpAddress,
        [string] $SkuName = '',
        [object] $Zones = @(),
        [string] $Fqdn = '',
        [string] $Allocation = 'Static'
    )

    [PSCustomObject]@{
        id = $Id; name = $Name; location = $Owner.location; resourceGroup = $Owner.resourceGroup; subscriptionId = $Owner.subscriptionId
        tags = $Owner.tags; zones = $Zones; skuName = $SkuName; ipAddress = $IpAddress; allocation = $Allocation
        ipVersion = if ($IpAddress -match ':') { 'IPv6' } else { 'IPv4' }; fqdn = $Fqdn; ddosMode = ''
    }
}

function New-PseudoFields {
    param(
        [object] $Pip,
        [object] $Owner,
        [string] $ServiceType,
        [string] $IpSource
    )

    @{
        IpAddress = $Pip.ipAddress; IpVersion = $Pip.ipVersion; Allocation = $Pip.allocation; Fqdn = $Pip.fqdn
        ServiceType = $ServiceType; OwnerType = Get-ResourceTypeFromId "$($Owner.id)/"; OwnerName = $Owner.name
        OwnerResourceGroup = $Owner.resourceGroup; OwnerService = ''; OwnerId = $Owner.id
        Status = $script:StatusUnknown; Reason = ''; Ports = ''; Backends = ''; NsgRules = ''; Waf = ''; Ddos = ''; Prefix = ''
        IpSource = $IpSource
    }
}

# Instance-level public IPs of Uniform VMSS (including AKS node pools with enableNodePublicIP) are not ARM resources.
function Get-ScaleSetPublicIpRows {
    foreach ($vmss in $script:Data.ScaleSets) {
        if ($vmss.orchestrationMode -ieq 'Flexible') { continue }
        $items = Get-ResourceSetting -Resource $vmss -Uri "$($vmss.id)/publicipaddresses?api-version=2018-10-01" -Step 'VMSS 实例公网 IP' -List
        $aks = Get-AksForResourceGroup $vmss.subscriptionId $vmss.resourceGroup
        foreach ($item in @($items)) {
            if ($null -eq $item) { continue }
            $ipConfigId = [string] (Get-Value $item 'properties', 'ipConfiguration', 'id')
            $instance = if ($ipConfigId -match '/virtualMachines/([^/]+)/networkInterfaces/([^/]+)/ipConfigurations/([^/]+)') { $Matches } else { @{} }
            $nicConfig = @(Get-Array $vmss 'nicConfigs') | Where-Object { (Get-Value $_ 'name') -eq $instance[2] } | Select-Object -First 1
            $ipConfig = @(Get-Array $nicConfig 'properties', 'ipConfigurations') | Where-Object { (Get-Value $_ 'name') -eq $instance[3] } | Select-Object -First 1
            $pip = New-PseudoPip -Owner $vmss -Name "$($vmss.name)/实例$($instance[1])/$($item.name)" -Id $item.id `
                -IpAddress ([string] (Get-Value $item 'properties', 'ipAddress')) -SkuName ([string] (Get-Value $item 'sku', 'name')) `
                -Zones @(Get-Array $item 'zones') -Fqdn ([string] (Get-Value $item 'properties', 'dnsSettings', 'fqdn')) `
                -Allocation ([string] (Get-Value $item 'properties', 'publicIPAllocationMethod'))
            $f = New-PseudoFields -Pip $pip -Owner $vmss -ServiceType $(if ($aks) { 'AKS集群' } else { '虚拟机规模集(VMSS)' }) -IpSource 'VMSS实例IP'
            $f.OwnerService = if ($aks) { "AKS 集群 $($aks.name)；节点公网 IP（enableNodePublicIP），实例 $($instance[1])" } else { "实例 $($instance[1])，网卡 $($instance[2])" }
            $nsg = Get-NsgExposure -NicNsgId ([string] (Get-Value $nicConfig 'properties', 'networkSecurityGroup', 'id')) `
                -SubnetNsgId $script:SubnetNsg[(Get-Key ([string] (Get-Value $ipConfig 'properties', 'subnet', 'id')))] -PublicIpSku $pip.skuName
            $f.Status = $nsg.Exposure.Status
            $f.Reason = $nsg.Exposure.Reason
            $f.NsgRules = $nsg.Rules
            $f.Ports = $nsg.Ports
            if (-not $pip.ipAddress) {
                $f.Status = $script:StatusUnallocated
                $f.Reason = "当前没有分配 IP 地址。$($f.Reason)"
            }
            New-PublicIpRow -Pip $pip -Fields $f
        }
    }
}

function Get-PlatformPublicIpRows {
    foreach ($firewall in $script:Data.AzureFirewalls) {
        $index = 0
        foreach ($address in @(Get-Array $firewall 'hubPublicIps')) {
            $index++
            $ip = [string] (Get-Value $address 'address')
            $pip = New-PseudoPip -Owner $firewall -Name "$($firewall.name)/公网IP$index" -Id "$($firewall.id)/hubPublicIPs/$index" -IpAddress $ip -SkuName 'Standard'
            $f = New-PseudoFields -Pip $pip -Owner $firewall -ServiceType 'Azure防火墙(vWAN安全中心)' -IpSource 'vWAN平台IP'
            Set-FirewallExposure -Fields $f -Firewall $firewall -IpAddress $ip
            $f.OwnerService = "$($f.OwnerService)；虚拟中心 $(Get-ResourceNameFromId $firewall.virtualHubId)"
            New-PublicIpRow -Pip $pip -Fields $f
        }
    }
    foreach ($gateway in $script:Data.VwanVpnGateways) {
        $addresses = @(@(Get-Array $gateway 'ipConfigurations' | ForEach-Object { Get-Value $_ 'publicIpAddress' }) +
            @(Get-Array $gateway 'bgpPeeringAddresses' | ForEach-Object { Get-Array $_ 'tunnelIpAddresses' })) |
            Where-Object { $_ -and -not (Test-PrivateIp $_) } | Select-Object -Unique
        $index = 0
        foreach ($ip in $addresses) {
            $index++
            $pip = New-PseudoPip -Owner $gateway -Name "$($gateway.name)/公网IP$index" -Id "$($gateway.id)/publicIPs/$index" -IpAddress $ip -SkuName 'Standard'
            $f = New-PseudoFields -Pip $pip -Owner $gateway -ServiceType 'VPN网关(vWAN)' -IpSource 'vWAN平台IP'
            $f.Status = $script:StatusOpen
            $f.Reason = 'vWAN VPN 网关公网入口（IKE/IPsec，需要对端认证）'
            $f.OwnerService = "虚拟中心 $(Get-ResourceNameFromId $gateway.virtualHubId)"
            New-PublicIpRow -Pip $pip -Fields $f
        }
    }
}

function Get-PublicIpRows {
    foreach ($pip in $script:Data.PublicIps) {
        $f = @{
            IpAddress = $pip.ipAddress; IpVersion = $pip.ipVersion; Allocation = $pip.allocation; Fqdn = $pip.fqdn
            ServiceType = ''; OwnerType = ''; OwnerName = ''; OwnerResourceGroup = ''; OwnerService = ''; OwnerId = ''
            Status = $script:StatusUnknown; Reason = ''; Ports = ''; Backends = ''; NsgRules = ''; Waf = ''
            Ddos = $pip.ddosMode; Prefix = Get-ResourceNameFromId $pip.prefixId
        }
        $ipConfigId = [string] $pip.ipConfigId
        $ownerId = Get-ParentResourceId $ipConfigId
        $ownerType = Get-ResourceTypeFromId $ipConfigId
        $apim = $script:ApimByPublicIpId[(Get-Key $pip.id)]
        if ($ownerId) {
            $f.OwnerId = $ownerId
            $f.OwnerType = $ownerType
            $f.OwnerName = Get-ResourceNameFromId $ownerId
            $f.OwnerResourceGroup = Get-ResourceGroupFromId $ownerId
        }
        $aks = if ($ownerId) { Get-AksForResourceGroup $pip.subscriptionId $f.OwnerResourceGroup } else { Get-AksForResourceGroup $pip.subscriptionId $pip.resourceGroup }

        if ($apim) {
            $f.ServiceType = 'API Management'
            $f.OwnerType = 'microsoft.apimanagement/service'
            $f.OwnerName = $apim.name
            $f.OwnerResourceGroup = $apim.resourceGroup
            $f.OwnerId = $apim.id
            $f.Ports = $apim.gatewayUrl
            if ($apim.vnetType -ieq 'Internal') {
                $f.Status = $script:StatusClosed
                $f.Reason = 'APIM 为内部 VNet 模式，此公网 IP 只用于管理平面'
            }
            else {
                $f.Status = $script:StatusOpen
                $f.Reason = "APIM 网关对公网开放（VNet 模式：$(if ($apim.vnetType) { $apim.vnetType } else { 'None' })）"
            }
        }
        elseif ($ipConfigId) {
            switch ($ownerType) {
                'microsoft.network/networkinterfaces' {
                    $nic = $script:NicByIpConfig[(Get-Key $ipConfigId)]
                    if (-not $nic) {
                        $f.ServiceType = '网卡(未挂载VM)'
                        $f.Reason = '找不到网卡信息，请人工确认'
                        break
                    }
                    if ($nic.vmId) {
                        $f.ServiceType = '虚拟机(VM)'
                        $f.OwnerType = 'microsoft.compute/virtualmachines'
                        $f.OwnerName = Get-ResourceNameFromId $nic.vmId
                        $f.OwnerResourceGroup = Get-ResourceGroupFromId $nic.vmId
                        $f.OwnerId = $nic.vmId
                        $f.OwnerService = "网卡 $($nic.nicName)，私有 IP $($nic.privateIp)"
                    }
                    else {
                        $f.ServiceType = '网卡(未挂载VM)'
                        $f.OwnerService = "私有 IP $($nic.privateIp)"
                    }
                    $nsg = Get-NsgExposure -NicNsgId $nic.nsgId -SubnetNsgId $script:SubnetNsg[(Get-Key $nic.subnetId)] -PublicIpSku $pip.skuName
                    $f.Status = $nsg.Exposure.Status
                    $f.Reason = $nsg.Exposure.Reason
                    $f.NsgRules = $nsg.Rules
                    $f.Ports = $nsg.Ports
                }
                'microsoft.compute/virtualmachinescalesets' {
                    $f.ServiceType = '虚拟机规模集(VMSS)'
                    $f.Reason = 'VMSS 实例级公网 IP，开放范围取决于 VMSS 网络配置中的 NSG'
                }
                'microsoft.network/loadbalancers' {
                    $f.ServiceType = '负载均衡(LB)前端'
                    $lb = $script:LoadBalancerById[(Get-Key $ownerId)]
                    if (-not $lb) {
                        $f.Reason = '找不到负载均衡信息，请人工确认'
                        break
                    }
                    $info = Get-LoadBalancerFrontendInfo -LoadBalancer $lb -FrontendId $ipConfigId
                    $f.Ports = $info.Ports
                    $f.Backends = $info.Backends
                    if ($info.InboundCount -gt 0) {
                        $f.Status = $script:StatusOpen
                        $f.Reason = "负载均衡有 $($info.InboundCount) 条入站规则对外开放（后端 NSG 可能进一步限制来源）"
                    }
                    elseif ($info.OutboundCount -gt 0) {
                        $f.Status = $script:StatusOutboundOnly
                        $f.Reason = '只用于负载均衡出站规则（SNAT），没有入站规则'
                    }
                    else {
                        $f.Status = $script:StatusClosed
                        $f.Reason = '前端没有配置入站或出站规则'
                    }
                }
                'microsoft.network/applicationgateways' {
                    $f.ServiceType = '应用网关(AppGW)'
                    $gateway = $script:AppGatewayById[(Get-Key $ownerId)]
                    if (-not $gateway) {
                        $f.Reason = '找不到应用网关信息，请人工确认'
                        break
                    }
                    $info = Get-AppGatewayFrontendInfo -Gateway $gateway -FrontendId $ipConfigId
                    $f.Ports = $info.Listeners
                    $f.Backends = $info.Backends
                    $f.Waf = $info.Waf
                    $f.OwnerService = "SKU $($gateway.skuName)"
                    if ($info.ListenerCount -gt 0) {
                        $f.Status = $script:StatusOpen
                        $f.Reason = "公网前端有 $($info.ListenerCount) 个监听器"
                    }
                    else {
                        $f.Status = $script:StatusClosed
                        $f.Reason = '公网前端没有监听器（v2 SKU 必须保留公网前端用于管理）'
                    }
                }
                'microsoft.network/virtualnetworkgateways' {
                    $gateway = $script:VnetGatewayById[(Get-Key $ownerId)]
                    $gatewayType = if ($gateway) { $gateway.gatewayType } else { '' }
                    $f.OwnerService = if ($gateway) { "SKU $($gateway.skuName) $($gateway.vpnType)" } else { '' }
                    if ($gatewayType -ieq 'ExpressRoute') {
                        $f.ServiceType = 'ExpressRoute网关'
                        $f.Status = $script:StatusClosed
                        $f.Reason = 'ExpressRoute 网关的公网 IP 只用于平台管理'
                    }
                    else {
                        $f.ServiceType = 'VPN网关'
                        $f.Status = $script:StatusOpen
                        $f.Reason = 'VPN 网关公网入口（IKE/IPsec，需要对端认证）'
                    }
                }
                'microsoft.network/azurefirewalls' {
                    $f.ServiceType = 'Azure防火墙'
                    $firewall = $script:FirewallById[(Get-Key $ownerId)]
                    $isManagement = $firewall -and $firewall.mgmtIpConfigId -and ((Get-Key $firewall.mgmtIpConfigId) -eq (Get-Key $ipConfigId))
                    Set-FirewallExposure -Fields $f -Firewall $firewall -IpAddress $pip.ipAddress -Management:$isManagement
                }
                'microsoft.compute/cloudservices' {
                    $f.ServiceType = '云服务(外延支持)'
                    $f.Status = $script:StatusOpen
                    $f.Reason = 'Cloud Service 公网入口，开放端口见服务定义（.csdef）的输入终结点'
                }
                'microsoft.network/bastionhosts' {
                    $f.ServiceType = 'Bastion'
                    $f.Status = $script:StatusOpen
                    $f.Reason = 'Azure Bastion 对公网开放 443 端口（需要 Entra ID 登录）'
                }
                'microsoft.network/virtualhubs' {
                    $f.ServiceType = '虚拟中心(vWAN/Route Server)'
                    $f.Status = $script:StatusClosed
                    $f.Reason = '路由服务器或虚拟中心使用的平台管理 IP'
                }
                default {
                    $f.ServiceType = "其他：$ownerType"
                    $f.Reason = '未识别的关联资源类型，请人工确认'
                }
            }
        }
        elseif ($pip.natGatewayId) {
            $f.ServiceType = 'NAT网关'
            $f.OwnerType = 'microsoft.network/natgateways'
            $f.OwnerName = Get-ResourceNameFromId $pip.natGatewayId
            $f.OwnerResourceGroup = Get-ResourceGroupFromId $pip.natGatewayId
            $f.OwnerId = $pip.natGatewayId
            $f.Status = $script:StatusOutboundOnly
            $f.Reason = '只用于 NAT 网关出站，不接收入站连接'
        }
        else {
            $f.ServiceType = '闲置Public IP'
            $f.Status = $script:StatusIdle
            $f.Reason = '没有关联任何资源'
        }

        if ($aks -and $f.ServiceType -in '负载均衡(LB)前端', '虚拟机规模集(VMSS)', '闲置Public IP') {
            $notes = @("AKS 集群 $($aks.name)")
            $service = Get-TagValue $pip.tags 'k8s-azure-service'
            if ($service) { $notes += "K8s 服务 $service" }
            if ((Get-TagValue $pip.tags 'aks-managed-type') -match 'outbound') { $notes += 'AKS 托管出站 IP' }
            $f.OwnerService = $notes -join '；'
            if ($f.ServiceType -ne '闲置Public IP') {
                $f.ServiceType = 'AKS集群'
            }
        }
        elseif (-not $aks) {
            $managed = Get-ManagedOwner $pip.subscriptionId $(if ($f.OwnerResourceGroup) { $f.OwnerResourceGroup } else { $pip.resourceGroup })
            if ($managed -and $managed.Label -ne 'AKS集群') {
                $f.OwnerService = (@($managed.Text, $(if ($f.ServiceType) { "原类型 $($f.ServiceType)" }), $f.OwnerService) | Where-Object { $_ }) -join '；'
                if ($f.ServiceType -ne '闲置Public IP') { $f.ServiceType = $managed.Label }
            }
        }
        if (-not $pip.ipAddress -and $f.Status -ne $script:StatusIdle) {
            $f.Status = $script:StatusUnallocated
            $f.Reason = "当前没有分配 IP 地址（动态 IP 的资源可能已停止）。$($f.Reason)"
        }
        New-PublicIpRow -Pip $pip -Fields $f
    }

    foreach ($prefix in $script:Data.PublicIpPrefixes) {
        $f = @{
            IpAddress = $prefix.ipPrefix; IpVersion = $prefix.ipVersion; Allocation = 'Static'; Fqdn = ''
            ServiceType = 'Public IP前缀'; OwnerType = ''; OwnerName = ''; OwnerResourceGroup = ''; OwnerService = ''; OwnerId = ''
            Status = $script:StatusIdle; Reason = '前缀中还没有分配 Public IP'; Ports = ''; Backends = ''; NsgRules = ''; Waf = ''
            Ddos = ''; Prefix = $prefix.name
        }
        if ($prefix.natGatewayId) {
            $f.OwnerType = 'microsoft.network/natgateways'
            $f.OwnerName = Get-ResourceNameFromId $prefix.natGatewayId
            $f.OwnerResourceGroup = Get-ResourceGroupFromId $prefix.natGatewayId
            $f.OwnerId = $prefix.natGatewayId
            $f.Status = $script:StatusOutboundOnly
            $f.Reason = '整个前缀用于 NAT 网关出站'
        }
        elseif ([int] "0$($prefix.ipCount)" -gt 0) {
            $f.Status = $script:StatusClosed
            $f.Reason = "前缀本身不接收流量；已分配的 $($prefix.ipCount) 个 Public IP 见各自的行"
        }
        New-PublicIpRow -Pip $prefix -Fields $f
    }

    Get-ScaleSetPublicIpRows
    Get-PlatformPublicIpRows
}

#endregion

#region PaaS public endpoints

function New-EndpointRow {
    param(
        [object] $Resource,
        [hashtable] $Fields
    )

    $value = { param($Name) if ($Fields.ContainsKey($Name) -and $null -ne $Fields[$Name]) { $Fields[$Name] } else { '' } }
    $status = $Fields.Exposure.Status
    [PSCustomObject][ordered]@{
        订阅名称 = Get-SubscriptionName $Resource.subscriptionId
        订阅ID = $Resource.subscriptionId
        资源组 = $Resource.resourceGroup
        资源名称 = $Resource.name
        服务类型 = $Fields.ServiceType
        子类型 = & $value 'SubType'
        位置 = Get-Value $Resource 'location'
        公网端点 = & $value 'Endpoint'
        平台公网IP = & $value 'PlatformIps'
        DNS解析IP = ''
        公网IP = & $value 'PlatformIps'
        公网访问开关 = & $value 'PublicNetworkAccess'
        防火墙默认动作 = & $value 'DefaultAction'
        IP白名单 = & $value 'IpRules'
        VNet规则数 = & $value 'VnetRuleCount'
        私有终结点数 = [int] "0$(Get-Value $Resource 'privateEndpoints')"
        公网状态 = $status
        是否公网可访问 = Get-ExposureFlag $status
        判断依据 = $Fields.Exposure.Reason
        出站IP = & $value 'OutboundIps'
        所属托管服务 = $(if ($Resource.PSObject.Properties['resourceGroup'] -and $Resource.resourceGroup) { $managed = Get-ManagedOwner $Resource.subscriptionId $Resource.resourceGroup; if ($managed) { $managed.Text } else { '' } } else { '' })
        补充信息 = & $value 'Extra'
        标签 = Format-Tags (Get-Value $Resource 'tags')
        资源ID = $Resource.id
    }
}

function Get-RuleValues {
    param(
        [object] $Rules,
        [string] $Property
    )

    @(Get-Array $Rules | ForEach-Object { Get-Value $_ $Property }) | Where-Object { $_ }
}

# Reads the IP firewall shapes used by most PaaS resource providers.
function Get-GenericNetworkRules {
    param([object] $Resource)

    $defaultAction = ''
    $ipRules = [System.Collections.Generic.List[string]]::new()
    $vnetCount = 0
    $found = $false
    foreach ($container in @($Resource.networkAcls, $Resource.networkRuleSet, $Resource.networkRuleSets)) {
        if ($null -eq $container) { continue }
        $action = [string] (Get-Value $container 'defaultAction')
        if ($action) { $defaultAction = $action; $found = $true }
        foreach ($rule in @(Get-Array $container 'ipRules')) {
            $ruleAction = [string] (Get-Value $rule 'action')
            if ($ruleAction -and $ruleAction -notin 'Allow', 'Accept') { continue }
            $value = [string] (Get-Value $rule 'value')
            if (-not $value) { $value = [string] (Get-Value $rule 'ipMask') }
            if ($value) { $ipRules.Add($value); $found = $true }
        }
        $vnetCount += @(Get-Array $container 'virtualNetworkRules').Count
    }
    $inbound = @(Get-Array $Resource.inboundIpRules | Where-Object { (Get-Value $_ 'action') -ine 'Deny' } | ForEach-Object { Get-Value $_ 'ipMask' })
    if ($inbound.Count -gt 0) {
        foreach ($value in $inbound) { $ipRules.Add([string] $value) }
        if (-not $defaultAction) { $defaultAction = 'Deny' }
        $found = $true
    }
    $filters = @(Get-Array $Resource.ipFilterRules)
    if ($filters.Count -gt 0) {
        $rejectAll = @($filters | Where-Object { (Get-Value $_ 'action') -ieq 'Reject' -and (Get-SourceClass ([string] (Get-Value $_ 'ipMask'))) -eq 'open' }).Count -gt 0
        foreach ($filter in ($filters | Where-Object { (Get-Value $_ 'action') -ieq 'Accept' })) { $ipRules.Add([string] (Get-Value $filter 'ipMask')) }
        if (-not $defaultAction) { $defaultAction = if ($rejectAll) { 'Deny' } else { 'Allow' } }
        $found = $true
    }
    $topRules = @(Get-Array $Resource.ipRules | ForEach-Object { if ($_ -is [string]) { $_ } else { Get-Value $_ 'ipAddressOrRange'; Get-Value $_ 'value' } } | Where-Object { $_ })
    if ($topRules.Count -gt 0) {
        foreach ($value in $topRules) { $ipRules.Add([string] $value) }
        if (-not $defaultAction) { $defaultAction = 'Deny' }
        $found = $true
    }
    [PSCustomObject]@{ Found = $found; DefaultAction = $defaultAction; IpRules = @($ipRules | Select-Object -Unique); VnetCount = $vnetCount }
}

function Get-HostsFromEndpoint {
    param([string] $Endpoint)

    foreach ($item in ($Endpoint -split ';')) {
        $text = $item.Trim()
        if (-not $text) { continue }
        $hostName = if ($text -match '^[a-z][a-z0-9+.-]*://') {
            try { ([System.Uri] $text).Host } catch { '' }
        }
        else { ($text -split '[:/]')[0] }
        if ($hostName -and -not $hostName.StartsWith('*') -and $hostName.Contains('.')) {
            $hostName.ToLowerInvariant().TrimEnd('.')
        }
    }
}

function Get-AppServiceExposure {
    param(
        [object] $Site,
        [object] $Config,
        [object] $Ase
    )

    $pna = [string] (Get-Value $Config 'properties', 'publicNetworkAccess')
    if (-not $pna) { $pna = $Site.publicNetworkAccess }
    if ($pna -ieq 'Disabled') {
        return New-Exposure $script:StatusClosed '已禁用公网访问（publicNetworkAccess=Disabled）'
    }
    if ($Ase -and $Ase.ilbMode -and $Ase.ilbMode -ine 'None') {
        return New-Exposure $script:StatusClosed "部署在内部负载均衡 ASE（$($Ase.name)）中，只能从内网访问"
    }
    if ($null -eq $Config) {
        return New-Exposure $script:StatusUnknown '读取访问限制失败，请人工确认'
    }
    $rules = @(Get-Array $Config 'properties', 'ipSecurityRestrictions')
    $defaultAction = [string] (Get-Value $Config 'properties', 'ipSecurityRestrictionsDefaultAction')
    $allowAll = @($rules | Where-Object { (Get-Value $_ 'action') -ieq 'Allow' -and (Get-Value $_ 'ipAddress') -ieq 'Any' })
    $allowRules = @($rules | Where-Object { (Get-Value $_ 'action') -ieq 'Allow' -and (Get-Value $_ 'ipAddress') -ine 'Any' })
    $denyRules = @($rules | Where-Object { (Get-Value $_ 'action') -ieq 'Deny' -and (Get-Value $_ 'ipAddress') -ine 'Any' })
    if ($allowAll.Count -gt 0 -or $defaultAction -ieq 'Allow' -or $rules.Count -eq 0) {
        $note = if ($denyRules.Count -gt 0) { "（另有 $($denyRules.Count) 条拒绝规则）" } else { '' }
        return New-Exposure $script:StatusOpen "访问限制允许所有来源$note"
    }
    if ($allowRules.Count -gt 0) {
        return New-Exposure $script:StatusRestricted "访问限制只允许 $($allowRules.Count) 条规则中的来源（IP/服务标记/VNet）"
    }
    New-Exposure $script:StatusClosed '访问限制拒绝所有来源'
}

function Format-AppServiceRules {
    param([object[]] $Rules)

    Join-Text -Items @($Rules | ForEach-Object {
            $source = Get-Value $_ 'ipAddress'
            if (-not $source) { $source = Get-Value $_ 'vnetSubnetResourceId' | ForEach-Object { "VNet:$(Get-ResourceNameFromId $_)" } }
            if ((Get-Value $_ 'tag') -ieq 'ServiceTag') { $source = "服务标记:$source" }
            "$(Get-Value $_ 'action') $source($(Get-Value $_ 'priority'))"
        })
}

function Get-EndpointRows {
    $searchSuffix = switch ($script:CloudName) {
        'AzureChinaCloud' { 'search.azure.cn' }
        'AzureUSGovernment' { 'search.azure.us' }
        default { 'search.windows.net' }
    }

    foreach ($cluster in $script:Data.AksClusters) {
        $ranges = @(Get-Array $cluster 'authorizedRanges')
        $exposure = if ($cluster.privateCluster) { New-Exposure $script:StatusClosed '私有集群，API Server 只能从内网访问' }
        elseif ($ranges.Count -gt 0) { New-Exposure $script:StatusRestricted "API Server 只允许 $($ranges.Count) 个授权 IP 段访问" }
        else { New-Exposure $script:StatusOpen 'API Server 公网端点未配置授权 IP 段（仍需 Kubernetes 认证）' }
        New-EndpointRow $cluster @{
            ServiceType = 'AKS集群'; SubType = "API Server，K8s $($cluster.kubernetesVersion)"
            Endpoint = if ($cluster.privateCluster) { $cluster.privateFqdn } else { $cluster.fqdn }
            IpRules = Join-Text -Items $ranges; Exposure = $exposure
            Extra = "节点资源组 $($cluster.nodeResourceGroup)；出站方式 $($cluster.outboundType)；状态 $($cluster.powerState)"
        }
    }

    foreach ($apim in $script:Data.ApiManagement) {
        $exposure = if ($apim.vnetType -ieq 'Internal') { New-Exposure $script:StatusClosed '内部 VNet 模式，网关只能从内网访问' }
        elseif ($apim.publicNetworkAccess -ieq 'Disabled') { New-Exposure $script:StatusClosed '已禁用公网访问（publicNetworkAccess=Disabled）' }
        else { New-Exposure $script:StatusOpen "网关对公网开放（VNet 模式：$(if ($apim.vnetType) { $apim.vnetType } else { 'None' })）" }
        $customHosts = @(Get-Array $apim 'hostnameConfigurations' | ForEach-Object { "$(Get-Value $_ 'hostName')" })
        $regions = @(Get-Array $apim 'additionalLocations')
        $regionalUrls = @($regions | ForEach-Object { Get-Value $_ 'gatewayRegionalUrl' })
        $regionalIps = @($regions | ForEach-Object { Get-Array $_ 'publicIPAddresses' })
        New-EndpointRow $apim @{
            ServiceType = 'API Management'; SubType = "$($apim.skuName) $($apim.platformVersion)"
            Endpoint = Join-Text -Items (@($apim.gatewayUrl) + $customHosts + $regionalUrls + @(Get-Array $apim 'portalUrls'))
            PlatformIps = Join-Text -Items (@(Get-Array $apim 'publicIps') + $regionalIps); PublicNetworkAccess = $apim.publicNetworkAccess; Exposure = $exposure
            Extra = "私有 IP $(Join-Text -Items @(Get-Array $apim 'privateIps'))$(if ($regions) { "；其他区域 $(Join-Text -Items @($regions | ForEach-Object { Get-Value $_ 'location' }))" })"
        }
    }

    foreach ($ase in $script:Data.AppServiceEnvironments) {
        $isV3 = $ase.kind -match 'ASEV3'
        $uri = if ($isV3) { "$($ase.id)/configurations/networking?api-version=2022-03-01" } else { "$($ase.id)/capacities/virtualip?api-version=2022-03-01" }
        $network = Get-ResourceSetting -Resource $ase -Uri $uri -Step 'ASE 网络配置'
        $publicIps = if ($isV3) { @(Get-Array $network 'properties', 'externalInboundIpAddresses') } else { @(Get-Value $network 'serviceIpAddress') }
        $outbound = if ($isV3) { @(Get-Array $network 'properties', 'windowsOutboundIpAddresses') + @(Get-Array $network 'properties', 'linuxOutboundIpAddresses') } else { @(Get-Array $network 'outboundIpAddresses') }
        $internal = $ase.ilbMode -and $ase.ilbMode -ine 'None'
        $exposure = if ($internal) { New-Exposure $script:StatusClosed "内部负载均衡 ASE（$($ase.ilbMode)）" } else { New-Exposure $script:StatusOpen '外部 ASE，应用通过公网 IP 对外提供服务' }
        New-EndpointRow $ase @{
            ServiceType = 'ASE环境'; SubType = $ase.kind; Endpoint = $ase.dnsSuffix
            PlatformIps = Join-Text -Items $publicIps; OutboundIps = Join-Text -Items $outbound; Exposure = $exposure
        }
    }

    Write-Log -Level INFO "Reading App Service access restrictions for $(@($script:Data.WebApps).Count) apps..."
    $index = 0
    foreach ($site in $script:Data.WebApps) {
        $index++
        if ($index % 25 -eq 0) { Write-Log -Level INFO "  $index / $(@($script:Data.WebApps).Count)" }
        $ase = if ($site.aseId) { $script:AseById[(Get-Key $site.aseId)] } else { $null }
        $config = Get-ResourceSetting -Resource $site -Uri "$($site.id)/config/web?api-version=2022-03-01" -Step 'App Service 访问限制'
        $rules = @(Get-Array $config 'properties', 'ipSecurityRestrictions')
        $scmRules = @(Get-Array $config 'properties', 'scmIpSecurityRestrictions')
        $scmUseMain = Get-Value $config 'properties', 'scmIpSecurityRestrictionsUseMain'
        $scmText = if ($scmUseMain) { '与主站点相同' } else { Format-AppServiceRules $scmRules }
        $isSlot = $site.type -ieq 'microsoft.web/sites/slots'
        New-EndpointRow $site @{
            ServiceType = 'App Service'; SubType = "$($site.kind)$(if ($isSlot) { '（部署槽）' })"
            Endpoint = Join-Text -Items (@($site.defaultHostName) + @(Get-Array $site 'hostNames') + @(Get-Array $site 'enabledHostNames')) -Max 100
            PlatformIps = Join-Text -Items (@($site.inboundIp) + @("$($site.possibleInboundIps)" -split ',')); PublicNetworkAccess = $site.publicNetworkAccess
            DefaultAction = Get-Value $config 'properties', 'ipSecurityRestrictionsDefaultAction'
            IpRules = Format-AppServiceRules $rules; OutboundIps = $site.possibleOutboundIps
            Exposure = Get-AppServiceExposure -Site $site -Config $config -Ase $ase
            Extra = "状态 $($site.state)；HTTPS Only $(Format-Bool $site.httpsOnly)；SCM 访问限制 $scmText$(if ($ase) { "；ASE $($ase.name)" })$(if ($site.vnetSubnetId) { "；VNet 集成 $(Get-ResourceNameFromId $site.vnetSubnetId)" })"
        }
    }

    foreach ($account in $script:Data.StorageAccounts) {
        $ipRules = @(Get-RuleValues $account.ipRules 'value')
        $vnetCount = @(Get-Array $account 'vnetRules').Count
        $resourceCount = @(Get-Array $account 'resourceRules').Count
        $endpoints = $account.endpoints
        $hosts = @('blob', 'dfs', 'file', 'queue', 'table', 'web') | ForEach-Object { Get-Value $endpoints $_; Get-Value $account.secondaryEndpoints $_ } | Where-Object { $_ }
        New-EndpointRow $account @{
            ServiceType = '存储账户(Storage)'; SubType = "$($account.kind) $($account.skuName)"; Endpoint = Join-Text -Items @($hosts)
            PublicNetworkAccess = $account.publicNetworkAccess; DefaultAction = $account.defaultAction
            IpRules = Join-Text -Items $ipRules; VnetRuleCount = $vnetCount
            Exposure = Get-FirewallExposure -PublicNetworkAccess $account.publicNetworkAccess -DefaultAction $account.defaultAction -IpRules $ipRules -VnetRuleCount ($vnetCount + $resourceCount)
            Extra = "允许匿名 Blob 访问 $(Format-Bool $account.allowBlobPublicAccess)；绕过 $($account.bypass)；资源实例规则 $resourceCount"
        }
    }

    foreach ($vault in $script:Data.KeyVaults) {
        $ipRules = @(Get-RuleValues $vault.ipRules 'value')
        $vnetCount = @(Get-Array $vault 'vnetRules').Count
        New-EndpointRow $vault @{
            ServiceType = 'Key Vault'; SubType = $vault.skuName; Endpoint = $vault.endpoint
            PublicNetworkAccess = $vault.publicNetworkAccess; DefaultAction = $vault.defaultAction
            IpRules = Join-Text -Items $ipRules; VnetRuleCount = $vnetCount
            Exposure = Get-FirewallExposure -PublicNetworkAccess $vault.publicNetworkAccess -DefaultAction $vault.defaultAction -IpRules $ipRules -VnetRuleCount $vnetCount
        }
    }

    foreach ($account in $script:Data.CognitiveServices) {
        $ipRules = @(Get-RuleValues $account.ipRules 'value')
        $vnetCount = @(Get-Array $account 'vnetRules').Count
        New-EndpointRow $account @{
            ServiceType = 'Cognitive Services'; SubType = "$($account.kind) $($account.skuName)"; Endpoint = $account.endpoint
            PublicNetworkAccess = $account.publicNetworkAccess; DefaultAction = $account.defaultAction
            IpRules = Join-Text -Items $ipRules; VnetRuleCount = $vnetCount
            Exposure = Get-FirewallExposure -PublicNetworkAccess $account.publicNetworkAccess -DefaultAction $account.defaultAction -IpRules $ipRules -VnetRuleCount $vnetCount
        }
    }

    foreach ($account in $script:Data.CosmosDb) {
        $ipRules = @(Get-RuleValues $account.ipRules 'ipAddressOrRange')
        $vnetCount = @(Get-Array $account 'vnetRules').Count
        $defaultAction = if ($ipRules.Count -gt 0 -or $account.vnetFilter) { 'Deny' } else { 'Allow' }
        $cosmosHosts = @($account.endpoint) + @(Get-Array $account 'locations' | ForEach-Object { Get-Value $_ 'documentEndpoint' })
        $documentHost = @(Get-HostsFromEndpoint $account.endpoint) | Select-Object -First 1
        if ($documentHost -match '^[^.]+\.documents\.(.+)$') {
            $suffix = $Matches[1]
            $capabilities = @(Get-Array $account 'capabilities' | ForEach-Object { Get-Value $_ 'name' })
            if ($account.kind -ieq 'MongoDB') { $cosmosHosts += "$($account.name).mongo.cosmos.$suffix" }
            if ($capabilities -contains 'EnableCassandra') { $cosmosHosts += "$($account.name).cassandra.cosmos.$suffix" }
            if ($capabilities -contains 'EnableGremlin') { $cosmosHosts += "$($account.name).gremlin.cosmos.$suffix" }
            if ($capabilities -contains 'EnableTable') { $cosmosHosts += "$($account.name).table.cosmos.$suffix" }
        }
        New-EndpointRow $account @{
            ServiceType = 'Cosmos DB'; SubType = $account.kind; Endpoint = Join-Text -Items $cosmosHosts
            PublicNetworkAccess = $account.publicNetworkAccess; DefaultAction = $defaultAction
            IpRules = Join-Text -Items $ipRules; VnetRuleCount = $vnetCount
            Exposure = Get-FirewallExposure -PublicNetworkAccess $account.publicNetworkAccess -DefaultAction $defaultAction -IpRules $ipRules -VnetRuleCount $vnetCount
            Extra = if ($ipRules -contains '0.0.0.0') { '白名单中的 0.0.0.0 表示允许 Azure 数据中心访问' } else { '' }
        }
    }

    foreach ($service in $script:Data.SearchServices) {
        $ipRules = @(Get-RuleValues $service.ipRules 'value')
        $defaultAction = if ($ipRules.Count -gt 0) { 'Deny' } else { 'Allow' }
        $endpoint = if ($service.endpoint) { $service.endpoint } else { "https://$($service.name).$searchSuffix" }
        New-EndpointRow $service @{
            ServiceType = 'Azure Search'; SubType = $service.skuName; Endpoint = $endpoint
            PublicNetworkAccess = $service.publicNetworkAccess; DefaultAction = $defaultAction; IpRules = Join-Text -Items $ipRules
            Exposure = Get-FirewallExposure -PublicNetworkAccess $service.publicNetworkAccess -DefaultAction $defaultAction -IpRules $ipRules
        }
    }

    foreach ($server in $script:Data.SqlServers) {
        $fields = @{ ServiceType = 'Azure SQL'; SubType = $server.kind; Endpoint = $server.endpoint; PublicNetworkAccess = $server.publicNetworkAccess }
        if ($server.publicNetworkAccess -ieq 'Disabled') {
            $fields.Exposure = New-Exposure $script:StatusClosed '已禁用公网访问（publicNetworkAccess=Disabled）'
        }
        else {
            $firewall = Get-ResourceSetting -Resource $server -Uri "$($server.id)/firewallRules?api-version=2021-11-01" -Step 'SQL 防火墙规则' -List
            $vnetRules = Get-ResourceSetting -Resource $server -Uri "$($server.id)/virtualNetworkRules?api-version=2021-11-01" -Step 'SQL VNet 规则' -List
            if ($null -eq $firewall) {
                $fields.Exposure = New-Exposure $script:StatusUnknown '读取防火墙规则失败，请人工确认'
            }
            else {
                $vnetCount = if ($null -eq $vnetRules) { 0 } else { @($vnetRules).Count }
                $result = Get-RangeFirewallExposure -Rules $firewall -StartProperty 'startIpAddress' -EndProperty 'endIpAddress' -VnetRuleCount $vnetCount
                $fields.Exposure = $result.Exposure
                $fields.IpRules = $result.Rules
                $fields.VnetRuleCount = $vnetCount
            }
        }
        New-EndpointRow $server $fields
    }

    foreach ($instance in $script:Data.SqlManagedInstances) {
        $exposure = if ($instance.publicDataEndpoint) { New-Exposure $script:StatusOpen '已启用公共数据终结点（3342 端口，受子网 NSG 控制）' } else { New-Exposure $script:StatusClosed '未启用公共数据终结点' }
        $endpoint = if ($instance.publicDataEndpoint) { $instance.endpoint -replace '^([^.]+)\.', '$1.public.' } else { $instance.endpoint }
        New-EndpointRow $instance @{ ServiceType = 'Azure SQL托管实例'; SubType = $instance.skuName; Endpoint = $endpoint; Exposure = $exposure }
    }

    foreach ($cache in $script:Data.Redis) {
        $fields = @{ ServiceType = 'Redis Cache'; SubType = $cache.skuName; Endpoint = $cache.endpoint; PublicNetworkAccess = $cache.publicNetworkAccess; Extra = "非 SSL 端口 $(Format-Bool $cache.nonSslPort)" }
        if ($cache.publicNetworkAccess -ieq 'Disabled') {
            $fields.Exposure = New-Exposure $script:StatusClosed '已禁用公网访问（publicNetworkAccess=Disabled）'
        }
        elseif ($cache.subnetId) {
            $fields.Exposure = New-Exposure $script:StatusClosed "已注入 VNet 子网 $(Get-ResourceNameFromId $cache.subnetId)"
        }
        else {
            $firewall = Get-ResourceSetting -Resource $cache -Uri "$($cache.id)/firewallRules?api-version=2020-06-01" -Step 'Redis 防火墙规则' -List
            if ($null -eq $firewall) {
                $fields.Exposure = New-Exposure $script:StatusUnknown '读取防火墙规则失败，请人工确认'
            }
            elseif (@($firewall).Count -eq 0) {
                $fields.Exposure = New-Exposure $script:StatusOpen '没有配置防火墙规则，允许所有公网地址（仍需访问密钥）'
            }
            else {
                $result = Get-RangeFirewallExposure -Rules $firewall -StartProperty 'startIP' -EndProperty 'endIP'
                $fields.Exposure = $result.Exposure
                $fields.IpRules = $result.Rules
            }
        }
        New-EndpointRow $cache $fields
    }

    foreach ($namespace in $script:Data.MessagingNamespaces) {
        $isEventHub = $namespace.type -ieq 'microsoft.eventhub/namespaces'
        $apiVersion = '2021-11-01'
        $ruleSet = Get-ResourceSetting -Resource $namespace -Uri "$($namespace.id)/networkRuleSets/default?api-version=$apiVersion" -Step "$(if ($isEventHub) { 'Event Hub' } else { 'Service Bus' }) 网络规则"
        $pna = [string] (Get-Value $ruleSet 'properties', 'publicNetworkAccess')
        if (-not $pna) { $pna = $namespace.publicNetworkAccess }
        $defaultAction = [string] (Get-Value $ruleSet 'properties', 'defaultAction')
        $ipRules = @(Get-RuleValues (Get-Value $ruleSet 'properties', 'ipRules') 'ipMask')
        $vnetCount = @(Get-Array $ruleSet 'properties', 'virtualNetworkRules').Count
        $exposure = if ($null -eq $ruleSet) { New-Exposure $script:StatusUnknown '读取网络规则失败，请人工确认' }
        else {
            Get-FirewallExposure -PublicNetworkAccess $pna -DefaultAction $defaultAction -IpRules $ipRules -VnetRuleCount $vnetCount `
                -ServiceNote $(if ($vnetCount -eq 0) { '选择了“选定网络”但没有添加 IP 或 VNet 规则，平台仍允许公网访问（需访问密钥）' } else { '' })
        }
        New-EndpointRow $namespace @{
            ServiceType = if ($isEventHub) { 'Event Hub' } else { 'Service Bus' }; SubType = $namespace.skuName; Endpoint = $namespace.endpoint
            PublicNetworkAccess = $pna; DefaultAction = $defaultAction; IpRules = Join-Text -Items $ipRules; VnetRuleCount = $vnetCount
            Exposure = $exposure; Extra = "允许受信任的服务 $(Format-Bool (Get-Value $ruleSet 'properties', 'trustedServiceAccessEnabled'))"
        }
    }

    foreach ($workspace in $script:Data.MachineLearning) {
        $allowList = @(Get-Array $workspace 'ipAllowlist')
        $exposure = if ($workspace.publicNetworkAccess -ieq 'Disabled') { New-Exposure $script:StatusClosed '已禁用公网访问（publicNetworkAccess=Disabled）' }
        elseif ($allowList.Count -gt 0) { New-Exposure $script:StatusRestricted "只允许 $($allowList.Count) 个 IP 段访问" }
        elseif (-not $workspace.publicNetworkAccess -and [int] "0$($workspace.privateEndpoints)" -gt 0 -and -not $workspace.allowPublicBehindVnet) { New-Exposure $script:StatusClosed '有私有终结点且未允许公网访问（旧版设置）' }
        else { New-Exposure $script:StatusOpen '工作区对公网开放（仍需 Entra ID 认证）' }
        $discoveryHost = @(Get-HostsFromEndpoint $workspace.endpoint) | Select-Object -First 1
        $workspaceEndpoint = if ($workspace.workspaceId -and $discoveryHost) { "https://$($workspace.workspaceId).workspace.$discoveryHost; $($workspace.endpoint)" } else { $workspace.endpoint }
        New-EndpointRow $workspace @{
            ServiceType = 'ML Workspace'; SubType = $workspace.kind; Endpoint = $workspaceEndpoint
            PublicNetworkAccess = $workspace.publicNetworkAccess; IpRules = Join-Text -Items $allowList; Exposure = $exposure
        }

        $onlineEndpoints = Get-ResourceSetting -Resource $workspace -Uri "$($workspace.id)/onlineEndpoints?api-version=2024-04-01" -Step 'ML 在线终结点' -List
        foreach ($endpoint in @($onlineEndpoints)) {
            if ($null -eq $endpoint) { continue }
            $p = Get-Value $endpoint 'properties'
            $endpointPna = [string] (Get-Value $p 'publicNetworkAccess')
            $endpointExposure = if ($endpointPna -ieq 'Disabled') { New-Exposure $script:StatusClosed '在线终结点已禁用公网访问' }
            elseif ($workspace.publicNetworkAccess -ieq 'Disabled' -and -not $endpointPna) { New-Exposure $script:StatusClosed '工作区禁用了公网访问' }
            else { New-Exposure $script:StatusOpen "在线终结点对公网开放（认证方式 $(Get-Value $p 'authMode')）" }
            $row = [PSCustomObject]@{ id = $endpoint.id; name = "$($workspace.name)/$($endpoint.name)"; resourceGroup = $workspace.resourceGroup; subscriptionId = $workspace.subscriptionId; location = Get-Value $endpoint 'location'; tags = Get-Value $endpoint 'tags'; privateEndpoints = 0 }
            New-EndpointRow $row @{
                ServiceType = 'ML Workspace'; SubType = '在线终结点'; Endpoint = Join-Text -Items @((Get-Value $p 'scoringUri'), (Get-Value $p 'swaggerUri'))
                PublicNetworkAccess = $endpointPna; Exposure = $endpointExposure
            }
        }

        $computes = Get-ResourceSetting -Resource $workspace -Uri "$($workspace.id)/computes?api-version=2024-04-01" -Step 'ML 计算资源' -List
        foreach ($compute in @($computes)) {
            if ($null -eq $compute) { continue }
            $computeType = [string] (Get-Value $compute 'properties', 'computeType')
            $inner = Get-Value $compute 'properties', 'properties'
            $publicIp = [string] (Get-Value $inner 'connectivityEndpoints', 'publicIpAddress')
            $nodePublicIp = Get-Value $inner 'enableNodePublicIp'
            $subnetId = [string] (Get-Value $inner 'subnet', 'id')
            if ($computeType -notin 'ComputeInstance', 'AmlCompute') { continue }
            $hasPublicIp = $publicIp -or ($nodePublicIp -ne $false -and "$nodePublicIp" -ne 'False')
            $computeExposure = if ($hasPublicIp) {
                New-Exposure $script:StatusRestricted "计算节点有公网 IP，入站只允许 Azure ML/Batch 服务标记访问管理端口$(if ($subnetId) { '（子网 NSG 也可能放通其他端口）' })"
            }
            else { New-Exposure $script:StatusClosed '计算节点没有公网 IP（enableNodePublicIp=false）' }
            $row = [PSCustomObject]@{ id = $compute.id; name = "$($workspace.name)/$($compute.name)"; resourceGroup = $workspace.resourceGroup; subscriptionId = $workspace.subscriptionId; location = Get-Value $compute 'location'; tags = Get-Value $compute 'tags'; privateEndpoints = 0 }
            New-EndpointRow $row @{
                ServiceType = 'ML Workspace'; SubType = $(if ($computeType -eq 'ComputeInstance') { '计算实例' } else { '计算群集' }); PlatformIps = $publicIp
                Exposure = $computeExposure; Extra = "节点公网 IP $(Format-Bool $nodePublicIp)$(if ($subnetId) { "；子网 $(Get-ResourceNameFromId $subnetId)" })；VM 规格 $(Get-Value $inner 'vmSize')"
            }
        }
    }

    foreach ($registry in $script:Data.ContainerRegistries) {
        $ipRules = @(Get-RuleValues $registry.ipRules 'value')
        New-EndpointRow $registry @{
            ServiceType = '容器注册表(ACR)'; SubType = $registry.skuName; Endpoint = Join-Text -Items (@($registry.endpoint) + @(Get-Array $registry 'dataEndpoints'))
            PublicNetworkAccess = $registry.publicNetworkAccess; DefaultAction = $registry.defaultAction; IpRules = Join-Text -Items $ipRules
            Exposure = Get-FirewallExposure -PublicNetworkAccess $registry.publicNetworkAccess -DefaultAction $registry.defaultAction -IpRules $ipRules
        }
    }

    foreach ($server in $script:Data.FlexibleServers) {
        $isMySql = $server.type -ieq 'microsoft.dbformysql/flexibleservers'
        $label = if ($isMySql) { 'MySQL灵活服务器' } else { 'PostgreSQL灵活服务器' }
        $fields = @{ ServiceType = $label; SubType = $server.skuName; Endpoint = $server.endpoint; PublicNetworkAccess = $server.publicNetworkAccess }
        if ($server.delegatedSubnetId) {
            $fields.Exposure = New-Exposure $script:StatusClosed "VNet 集成（委托子网 $(Get-ResourceNameFromId $server.delegatedSubnetId)）"
        }
        elseif ($server.publicNetworkAccess -ieq 'Disabled') {
            $fields.Exposure = New-Exposure $script:StatusClosed '已禁用公网访问（publicNetworkAccess=Disabled）'
        }
        else {
            $apiVersion = if ($isMySql) { '2021-05-01' } else { '2022-12-01' }
            $firewall = Get-ResourceSetting -Resource $server -Uri "$($server.id)/firewallRules?api-version=$apiVersion" -Step "$label 防火墙规则" -List
            if ($null -eq $firewall) {
                $fields.Exposure = New-Exposure $script:StatusUnknown '读取防火墙规则失败，请人工确认'
            }
            else {
                $result = Get-RangeFirewallExposure -Rules $firewall -StartProperty 'startIpAddress' -EndProperty 'endIpAddress'
                $fields.Exposure = $result.Exposure
                $fields.IpRules = $result.Rules
            }
        }
        New-EndpointRow $server $fields
    }

    foreach ($group in $script:Data.ContainerGroups) {
        $ports = Join-Text -Items @(Get-Array $group 'ports' | ForEach-Object { "$(Get-Value $_ 'protocol') $(Get-Value $_ 'port')" })
        $exposure = if ($group.ipType -ieq 'Public') { New-Exposure $script:StatusOpen "容器组有公网 IP，开放端口 $ports" } else { New-Exposure $script:StatusClosed '只有私有 IP 或没有 IP' }
        New-EndpointRow $group @{ ServiceType = '容器实例(ACI)'; SubType = $group.ipType; Endpoint = $group.endpoint; PlatformIps = $group.ip; Exposure = $exposure; Extra = "端口 $ports" }
    }

    foreach ($resource in $script:Data.OtherPublicNetworkAccess) {
        $pna = [string] $resource.publicNetworkAccess
        $rules = Get-GenericNetworkRules $resource
        $exposure = if ($pna -ieq 'Disabled' -or $pna -ieq 'False') { New-Exposure $script:StatusClosed "已禁用公网访问（publicNetworkAccess=$pna）" }
        elseif ($pna -ieq 'SecuredByPerimeter') { New-Exposure $script:StatusRestricted '由网络安全边界（NSP）控制公网访问' }
        elseif ($rules.Found) { Get-FirewallExposure -PublicNetworkAccess $pna -DefaultAction $rules.DefaultAction -IpRules $rules.IpRules -VnetRuleCount $rules.VnetCount }
        else { New-Exposure $script:StatusOpen "$(if ($pna) { "publicNetworkAccess=$pna" } else { '没有公网访问开关' })，未发现 IP 规则（通用判断）" }
        $hosts = @(Get-Array $resource 'endpoints') + @(Get-Array $resource 'customDomains' | ForEach-Object { if ($_ -is [string]) { $_ } else { Get-Value $_ 'name' } })
        New-EndpointRow $resource @{
            ServiceType = "其他：$($resource.type)"; SubType = "$($resource.kind) $($resource.skuName)".Trim(); Endpoint = Join-Text -Items $hosts
            PublicNetworkAccess = $pna; DefaultAction = $rules.DefaultAction; IpRules = Join-Text -Items $rules.IpRules; VnetRuleCount = $rules.VnetCount
            Exposure = $exposure; Extra = if ($resource.state) { "状态 $($resource.state)" } else { '' }
        }
    }

    foreach ($resource in $script:Data.AzureMonitor) {
        $isWorkspace = $resource.type -ieq 'microsoft.operationalinsights/workspaces'
        $ingestionOpen = $resource.pnaIngestion -ine 'Disabled'
        $queryOpen = $resource.pnaQuery -ine 'Disabled'
        $exposure = if (-not $ingestionOpen -and -not $queryOpen) { New-Exposure $script:StatusClosed '数据引入和查询都已禁用公网访问' }
        else { New-Exposure $script:StatusOpen "公网$(if ($ingestionOpen) { '引入' })$(if ($ingestionOpen -and $queryOpen) { '和' })$(if ($queryOpen) { '查询' })已开放（需要密钥或 Entra ID 认证）" }
        $hosts = if ($isWorkspace) {
            if ($resource.customerId) {
                $suffix = switch ($script:CloudName) { 'AzureChinaCloud' { 'azure.cn' } 'AzureUSGovernment' { 'azure.us' } default { 'azure.com' } }
                @("$($resource.customerId).ods.opinsights.$suffix", "$($resource.customerId).oms.opinsights.$suffix")
            }
        }
        else { @([regex]::Matches([string] $resource.connectionString, 'Endpoint=([^;]+)') | ForEach-Object { $_.Groups[1].Value }) }
        New-EndpointRow $resource @{
            ServiceType = if ($isWorkspace) { 'Log Analytics' } else { 'Application Insights' }; Endpoint = Join-Text -Items @($hosts)
            PublicNetworkAccess = "引入 $($resource.pnaIngestion)；查询 $($resource.pnaQuery)"; Exposure = $exposure
        }
    }

    foreach ($server in $script:Data.SingleServers) {
        $label = switch ($server.type.ToLowerInvariant()) { 'microsoft.dbformysql/servers' { 'MySQL单服务器' } 'microsoft.dbforpostgresql/servers' { 'PostgreSQL单服务器' } default { 'MariaDB' } }
        $fields = @{ ServiceType = $label; SubType = $server.skuName; Endpoint = $server.endpoint; PublicNetworkAccess = $server.publicNetworkAccess }
        if ($server.publicNetworkAccess -ieq 'Disabled') {
            $fields.Exposure = New-Exposure $script:StatusClosed '已禁用公网访问（publicNetworkAccess=Disabled）'
        }
        else {
            $firewall = Get-ResourceSetting -Resource $server -Uri "$($server.id)/firewallRules?api-version=2017-12-01" -Step "$label 防火墙规则" -List
            $vnetRules = Get-ResourceSetting -Resource $server -Uri "$($server.id)/virtualNetworkRules?api-version=2017-12-01" -Step "$label VNet 规则" -List
            if ($null -eq $firewall) {
                $fields.Exposure = New-Exposure $script:StatusUnknown '读取防火墙规则失败，请人工确认'
            }
            else {
                $vnetCount = if ($null -eq $vnetRules) { 0 } else { @($vnetRules).Count }
                $result = Get-RangeFirewallExposure -Rules $firewall -StartProperty 'startIpAddress' -EndProperty 'endIpAddress' -VnetRuleCount $vnetCount
                $fields.Exposure = $result.Exposure
                $fields.IpRules = $result.Rules
                $fields.VnetRuleCount = $vnetCount
            }
        }
        New-EndpointRow $server $fields
    }

    foreach ($environment in $script:Data.ContainerAppEnvironments) {
        $exposure = if ($environment.internal) { New-Exposure $script:StatusClosed '内部环境，入口只能从 VNet 访问' }
        elseif ($environment.publicNetworkAccess -ieq 'Disabled') { New-Exposure $script:StatusClosed '已禁用公网访问（publicNetworkAccess=Disabled）' }
        else { New-Exposure $script:StatusOpen '外部环境，外部入口的应用通过此公网 IP 对外提供服务' }
        New-EndpointRow $environment @{
            ServiceType = 'Container Apps环境'; Endpoint = $environment.defaultDomain; PlatformIps = $(if (-not $environment.internal) { $environment.staticIp })
            PublicNetworkAccess = $environment.publicNetworkAccess; Exposure = $exposure
            Extra = "静态 IP $($environment.staticIp)；基础结构资源组 $($environment.infrastructureResourceGroup)"
        }
    }

    foreach ($app in $script:Data.ContainerApps) {
        $environment = $script:ContainerAppEnvironmentById[(Get-Key $app.environmentId)]
        $ingress = $app.ingress
        $restrictions = @(Get-Array $ingress 'ipSecurityRestrictions')
        $allowRules = @($restrictions | Where-Object { (Get-Value $_ 'action') -ieq 'Allow' })
        $exposure = if ($null -eq $ingress) { New-Exposure $script:StatusClosed '未启用入口（ingress）' }
        elseif (-not (Get-Value $ingress 'external')) { New-Exposure $script:StatusClosed '入口只允许环境内部访问' }
        elseif ($environment -and $environment.internal) { New-Exposure $script:StatusClosed "所在环境 $($environment.name) 为内部环境" }
        elseif ($environment -and $environment.publicNetworkAccess -ieq 'Disabled') { New-Exposure $script:StatusClosed "所在环境 $($environment.name) 已禁用公网访问" }
        elseif (Test-OpenIpRange @($allowRules | ForEach-Object { Get-Value $_ 'ipAddressRange' })) { New-Exposure $script:StatusOpen 'IP 限制允许 0.0.0.0/0' }
        elseif ($allowRules.Count -gt 0) { New-Exposure $script:StatusRestricted "IP 限制只允许 $($allowRules.Count) 个地址段" }
        else { New-Exposure $script:StatusOpen "外部入口对公网开放$(if ($restrictions) { "（另有 $($restrictions.Count) 条拒绝规则）" })" }
        $hosts = @(Get-Value $ingress 'fqdn') + @(Get-Array $ingress 'customDomains' | ForEach-Object { Get-Value $_ 'name' })
        New-EndpointRow $app @{
            ServiceType = 'Container Apps'; SubType = "端口 $(Get-Value $ingress 'targetPort') $(Get-Value $ingress 'transport')".Trim(); Endpoint = Join-Text -Items $hosts
            PlatformIps = $(if ($environment -and -not $environment.internal) { $environment.staticIp })
            IpRules = Join-Text -Items @($restrictions | ForEach-Object { "$(Get-Value $_ 'action') $(Get-Value $_ 'ipAddressRange')" })
            OutboundIps = Join-Text -Items @(Get-Array $app 'outboundIps'); Exposure = $exposure
            Extra = "环境 $(Get-ResourceNameFromId $app.environmentId)；状态 $($app.runningStatus)"
        }
    }

    foreach ($workflow in $script:Data.LogicApps) {
        $triggerTypes = @()
        $triggers = $workflow.triggers
        if ($triggers) { $triggerTypes = @($triggers.PSObject.Properties | ForEach-Object { [string] (Get-Value $_.Value 'type') }) }
        $inbound = @($triggerTypes | Where-Object { $_ -in 'Request', 'HttpWebhook', 'ApiConnectionWebhook' }).Count -gt 0
        $allowed = @(Get-Array $workflow.triggerAcl 'allowedCallerIpAddresses' | ForEach-Object { Get-Value $_ 'addressRange' })
        $exposure = if ($workflow.state -ieq 'Disabled') { New-Exposure $script:StatusClosed '逻辑应用已禁用' }
        elseif ($triggers -and -not $inbound) { New-Exposure $script:StatusClosed "没有 HTTP 请求类触发器（触发器类型 $(Join-Text -Items $triggerTypes)）" }
        elseif ($null -ne $workflow.triggerAcl -and $allowed.Count -eq 0) { New-Exposure $script:StatusRestricted '触发器只允许其他逻辑应用调用' }
        elseif (Test-OpenIpRange $allowed) { New-Exposure $script:StatusOpen '触发器 IP 限制包含 0.0.0.0/0' }
        elseif ($allowed.Count -gt 0) { New-Exposure $script:StatusRestricted "触发器只允许 $($allowed.Count) 个 IP 段调用" }
        else { New-Exposure $script:StatusOpen 'HTTP 触发器对公网开放（调用需要带 SAS 签名的 URL）' }
        New-EndpointRow $workflow @{
            ServiceType = 'Logic Apps'; SubType = '消耗计划'; Endpoint = $workflow.endpoint; IpRules = Join-Text -Items $allowed
            Exposure = $exposure; Extra = "状态 $($workflow.state)；触发器 $(Join-Text -Items $triggerTypes)"
        }
    }

    foreach ($workspace in $script:Data.Synapse) {
        $endpoints = $workspace.endpoints
        $hosts = @($endpoints.PSObject.Properties | ForEach-Object { [string] $_.Value })
        $fields = @{ ServiceType = 'Synapse'; Endpoint = Join-Text -Items $hosts; PublicNetworkAccess = $workspace.publicNetworkAccess; Extra = "托管 VNet $($workspace.managedVnet)；托管资源组 $($workspace.managedResourceGroup)" }
        if ($workspace.publicNetworkAccess -ieq 'Disabled') {
            $fields.Exposure = New-Exposure $script:StatusClosed '已禁用公网访问（publicNetworkAccess=Disabled）'
        }
        else {
            $firewall = Get-ResourceSetting -Resource $workspace -Uri "$($workspace.id)/firewallRules?api-version=2021-06-01" -Step 'Synapse 防火墙规则' -List
            if ($null -eq $firewall) { $fields.Exposure = New-Exposure $script:StatusUnknown '读取防火墙规则失败，请人工确认' }
            else {
                $result = Get-RangeFirewallExposure -Rules $firewall -StartProperty 'startIpAddress' -EndProperty 'endIpAddress'
                $fields.Exposure = $result.Exposure
                $fields.IpRules = $result.Rules
            }
        }
        New-EndpointRow $workspace $fields
    }

    foreach ($workspace in $script:Data.Databricks) {
        $exposure = if ($workspace.publicNetworkAccess -ieq 'Disabled') { New-Exposure $script:StatusClosed '已禁用公网访问（publicNetworkAccess=Disabled）' }
        else { New-Exposure $script:StatusOpen '工作区 URL 对公网开放（需要 Entra ID 认证，可在工作区内配置 IP 访问列表）' }
        New-EndpointRow $workspace @{
            ServiceType = 'Databricks'; SubType = $workspace.skuName; Endpoint = $workspace.endpoint; PublicNetworkAccess = $workspace.publicNetworkAccess; Exposure = $exposure
            Extra = "群集节点公网 IP $(if ($workspace.noPublicIp) { '否（安全群集连接）' } else { '是' })；VNet 注入 $(if ($workspace.customVnet) { Get-ResourceNameFromId $workspace.customVnet } else { '否' })；托管资源组 $(Get-ResourceNameFromId $workspace.managedResourceGroupId)"
        }
    }

    foreach ($cluster in $script:Data.HdInsight) {
        $endpoints = @(Get-Array $cluster 'endpoints')
        $publicHosts = @($endpoints | Where-Object { -not (Get-Value $_ 'privateIPAddress') } | ForEach-Object { Get-Value $_ 'location' })
        $exposure = if ($cluster.privateLink -ieq 'Enabled') { New-Exposure $script:StatusClosed '已启用私有链接，没有公网网关终结点' }
        else { New-Exposure $script:StatusOpen '群集网关（HTTPS 443、SSH 22）对公网开放（需要群集账号认证）' }
        New-EndpointRow $cluster @{
            ServiceType = 'HDInsight'; SubType = $cluster.clusterKind; Endpoint = Join-Text -Items $publicHosts; Exposure = $exposure
            Extra = "终结点 $(Join-Text -Items @($endpoints | ForEach-Object { "$(Get-Value $_ 'name') $(Get-Value $_ 'location'):$(Get-Value $_ 'port')" }))；连接方式 $($cluster.connection)；状态 $($cluster.state)"
        }
    }

    foreach ($cluster in $script:Data.ServiceFabric) {
        $isManaged = $cluster.type -ieq 'microsoft.servicefabric/managedclusters'
        $ports = if ($isManaged) { @("客户端 $($cluster.clientConnectionPort)", "HTTP 网关 $($cluster.httpGatewayConnectionPort)") + @(Get-Array $cluster 'loadBalancingRules' | ForEach-Object { "$(Get-Value $_ 'protocol') $(Get-Value $_ 'frontendPort')" }) } else { @() }
        New-EndpointRow $cluster @{
            ServiceType = 'Service Fabric'; SubType = $(if ($isManaged) { "托管群集 $($cluster.skuName)" } else { '经典群集' })
            Endpoint = Join-Text -Items @($cluster.managementEndpoint, $cluster.fqdn); PlatformIps = Join-Text -Items @($cluster.ipv4Address, $cluster.ipv6Address)
            Exposure = New-Exposure $script:StatusOpen "管理终结点对公网开放（需要证书或 Entra ID 认证）$(if ($cluster.allowRdpAccess) { '；已允许 RDP' })"
            Extra = if ($ports) { "端口 $(Join-Text -Items $ports)" } else { '公网 IP 和端口见所在资源组中的负载均衡行' }
        }
    }

    foreach ($account in $script:Data.BatchAccounts) {
        $access = $account.accountAccess
        $ipRules = @(Get-RuleValues (Get-Value $access 'ipRules') 'value')
        New-EndpointRow $account @{
            ServiceType = 'Batch'; SubType = $account.poolAllocationMode; Endpoint = $account.endpoint; PublicNetworkAccess = $account.publicNetworkAccess
            DefaultAction = Get-Value $access 'defaultAction'; IpRules = Join-Text -Items $ipRules
            Exposure = Get-FirewallExposure -PublicNetworkAccess $account.publicNetworkAccess -DefaultAction (Get-Value $access 'defaultAction') -IpRules $ipRules
        }
        $pools = Get-ResourceSetting -Resource $account -Uri "$($account.id)/pools?api-version=2024-02-01" -Step 'Batch 池' -List
        foreach ($pool in @($pools)) {
            if ($null -eq $pool) { continue }
            $network = Get-Value $pool 'properties', 'networkConfiguration'
            $provision = [string] (Get-Value $network 'publicIPAddressConfiguration', 'provision')
            $natPools = @(Get-Array $network 'endpointConfiguration', 'inboundNatPools')
            $userIps = @(Get-Array $network 'publicIPAddressConfiguration', 'ipAddressIds' | ForEach-Object { Get-ResourceNameFromId $_ })
            $exposure = if ($provision -ieq 'NoPublicIPAddresses') { New-Exposure $script:StatusClosed '池节点没有公网 IP' }
            elseif ($natPools.Count -gt 0) { New-Exposure $script:StatusOpen "池配置了 $($natPools.Count) 个入站 NAT 池" }
            else { New-Exposure $script:StatusRestricted '池节点有公网 IP，默认只允许 Batch 服务访问远程登录端口' }
            $row = [PSCustomObject]@{ id = $pool.id; name = "$($account.name)/$($pool.name)"; resourceGroup = $account.resourceGroup; subscriptionId = $account.subscriptionId; location = $account.location; tags = $null; privateEndpoints = 0 }
            New-EndpointRow $row @{
                ServiceType = 'Batch'; SubType = '池'; Exposure = $exposure
                Extra = "公网 IP 方式 $(if ($provision) { $provision } else { 'BatchManaged' })$(if ($userIps) { "；自有 IP $(Join-Text -Items $userIps)" })；节点数 $(Get-Value $pool 'properties', 'currentDedicatedNodes')；入站 NAT $(Join-Text -Items @($natPools | ForEach-Object { "$(Get-Value $_ 'protocol') $(Get-Value $_ 'frontendPortRangeStart')-$(Get-Value $_ 'frontendPortRangeEnd')→$(Get-Value $_ 'backendPort')" }))"
            }
        }
    }

    foreach ($service in $script:Data.SpringServices) {
        $apps = Get-ResourceSetting -Resource $service -Uri "$($service.id)/apps?api-version=2023-12-01" -Step 'Spring 应用' -List
        foreach ($app in @($apps)) {
            if ($null -eq $app) { continue }
            $p = Get-Value $app 'properties'
            $exposure = if (Get-Value $p 'public') { New-Exposure $script:StatusOpen '应用分配了公网终结点' } else { New-Exposure $script:StatusClosed '应用没有分配公网终结点' }
            $row = [PSCustomObject]@{ id = $app.id; name = "$($service.name)/$($app.name)"; resourceGroup = $service.resourceGroup; subscriptionId = $service.subscriptionId; location = $service.location; tags = $service.tags; privateEndpoints = 0 }
            New-EndpointRow $row @{
                ServiceType = 'Spring Apps'; SubType = $service.skuName; Endpoint = Join-Text -Items (@(Get-Value $p 'url') + @(Get-Value $p 'fqdn'))
                OutboundIps = Join-Text -Items @(Get-Array $service 'outboundIps'); Exposure = $exposure
                Extra = if ($service.vnet) { "VNet 注入 $(Get-ResourceNameFromId $service.vnet)" } else { '' }
            }
        }
    }

    foreach ($resource in $script:Data.CloudServices) {
        if ($resource.type -ieq 'microsoft.compute/cloudservices') { continue }
        $label = switch ($resource.type.ToLowerInvariant()) { 'microsoft.classicnetwork/reservedips' { '经典保留IP' } 'microsoft.classiccompute/virtualmachines' { '经典虚拟机' } default { '经典云服务' } }
        New-EndpointRow $resource @{
            ServiceType = $label; Endpoint = $resource.hostName; PlatformIps = $resource.ipAddress
            Exposure = New-Exposure $script:StatusUnknown '经典部署模型资源，开放端口需要在经典门户或 ASM 接口中确认'
        }
    }

    foreach ($profile in $script:Data.TrafficManagerProfiles) {
        $targets = @(Get-Array $profile 'endpoints' | ForEach-Object {
                $target = Get-Value $_ 'properties', 'target'
                if ($target) { "$(Get-Value $_ 'name')→$target（$(Get-Value $_ 'properties', 'endpointStatus')）" }
            })
        $exposure = if ($profile.profileStatus -ieq 'Disabled') { New-Exposure $script:StatusClosed '流量管理器配置文件已禁用' } else { New-Exposure $script:StatusOpen '公网 DNS 名称，按路由方式返回后端终结点' }
        New-EndpointRow $profile @{
            ServiceType = '流量管理器'; SubType = $profile.routingMethod; Endpoint = $profile.endpoint; Exposure = $exposure
            Extra = "后端终结点 $(Join-Text -Items $targets)"
        }
    }

    foreach ($endpoint in $script:Data.CdnEndpoints) {
        $isFrontDoor = $endpoint.type -ieq 'microsoft.cdn/profiles/afdendpoints'
        $origins = @(Get-Array $endpoint 'origins' | ForEach-Object { Get-Value $_ 'properties', 'hostName' })
        $disabled = $endpoint.enabledState -ieq 'Disabled' -or $endpoint.state -ieq 'Stopped'
        $exposure = if ($disabled) { New-Exposure $script:StatusClosed '终结点已停用' } else { New-Exposure $script:StatusOpen '公网 CDN/Front Door 终结点' }
        New-EndpointRow $endpoint @{
            ServiceType = if ($isFrontDoor) { 'Front Door' } else { 'CDN' }; SubType = Get-ResourceNameFromId (Get-ParentResourceId $endpoint.id)
            Endpoint = $endpoint.endpoint; Exposure = $exposure
            Extra = if ($origins) { "源站 $(Join-Text -Items $origins)" } else { '' }
        }
    }
}

#endregion

#region DNS and public IP mapping

function Get-ErrorText {
    param([System.Exception] $Exception)

    while ($Exception.InnerException) { $Exception = $Exception.InnerException }
    $Exception.Message
}

# Picks the first resolver that works: the given DNS server, then DNS over HTTPS, then the system resolver.
function Select-DnsMethod {
    $probeHost = ([System.Uri] $script:ArmEndpoint).Host
    $hasResolveDnsName = [bool] (Get-Command Resolve-DnsName -ErrorAction SilentlyContinue)
    if ($hasResolveDnsName -and $DnsServer) {
        try {
            [void] (Resolve-DnsName -Name $probeHost -Type A -Server $DnsServer -DnsOnly -QuickTimeout -ErrorAction Stop)
            return [PSCustomObject]@{ Method = 'server'; Label = "DNS 服务器 $DnsServer" }
        }
        catch {
            Write-Log -Level WARN "DNS server $DnsServer is not reachable ($(Get-ErrorText $_.Exception)); trying DNS over HTTPS."
        }
    }
    if ($DnsOverHttpsUrl) {
        try {
            $probe = Invoke-RestMethod -Uri ('{0}?name={1}&type=1' -f $DnsOverHttpsUrl, $probeHost) -Headers @{ accept = 'application/dns-json' } -TimeoutSec 15
            if ($null -ne (Get-Value $probe 'Status')) {
                return [PSCustomObject]@{ Method = 'doh'; Label = "DoH $DnsOverHttpsUrl" }
            }
        }
        catch {
            Write-Log -Level WARN "DNS over HTTPS $DnsOverHttpsUrl is not reachable ($(Get-ErrorText $_.Exception))."
        }
    }
    Write-Log -Level WARN 'Falling back to the system resolver; private DNS zones on this network may return private endpoint addresses.'
    if ($hasResolveDnsName) {
        return [PSCustomObject]@{ Method = 'system'; Label = '系统 DNS' }
    }
    [PSCustomObject]@{ Method = 'dotnet'; Label = '系统 DNS' }
}

function Resolve-HostNames {
    param(
        [string[]] $HostNames,
        [object] $Resolver
    )

    $pending = @($HostNames | Where-Object { $_ -and -not $script:DnsCache.ContainsKey($_) } | Select-Object -Unique)
    if ($pending.Count -eq 0) { return }
    Write-Log -Level INFO "Resolving $($pending.Count) host names via $($Resolver.Label)..."
    $method = $Resolver.Method
    $server = $DnsServer
    $dohUrl = $DnsOverHttpsUrl
    $results = $pending | ForEach-Object -ThrottleLimit 16 -Parallel {
        $hostName = $_
        $addresses = [System.Collections.Generic.List[string]]::new()
        $cnames = [System.Collections.Generic.List[string]]::new()
        $errorText = ''
        try {
            switch ($using:method) {
                'server' {
                    foreach ($record in @(Resolve-DnsName -Name $hostName -Type A -Server $using:server -DnsOnly -QuickTimeout -ErrorAction Stop)) {
                        if ("$($record.Type)" -eq 'A') { $addresses.Add([string] $record.IPAddress) }
                        elseif ("$($record.Type)" -eq 'CNAME') { $cnames.Add(([string] $record.NameHost).TrimEnd('.')) }
                    }
                }
                'doh' {
                    $response = $null
                    for ($attempt = 1; $attempt -le 3 -and $null -eq $response; $attempt++) {
                        try {
                            $response = Invoke-RestMethod -Uri ('{0}?name={1}&type=1' -f $using:dohUrl, [System.Uri]::EscapeDataString($hostName)) -Headers @{ accept = 'application/dns-json' } -TimeoutSec 15
                        }
                        catch {
                            if ($attempt -eq 3) { throw }
                            Start-Sleep -Milliseconds (500 * $attempt)
                        }
                    }
                    if ([int] $response.Status -eq 3) { throw '域名不存在（NXDOMAIN）' }
                    if ([int] $response.Status -ne 0) { throw "DNS 返回码 $($response.Status)" }
                    if ($response.PSObject.Properties['Answer']) {
                        foreach ($answer in @($response.Answer)) {
                            if ([int] $answer.type -eq 1) { $addresses.Add([string] $answer.data) }
                            elseif ([int] $answer.type -eq 5) { $cnames.Add(([string] $answer.data).TrimEnd('.')) }
                        }
                    }
                }
                'system' {
                    foreach ($record in @(Resolve-DnsName -Name $hostName -Type A -DnsOnly -QuickTimeout -ErrorAction Stop)) {
                        if ("$($record.Type)" -eq 'A') { $addresses.Add([string] $record.IPAddress) }
                        elseif ("$($record.Type)" -eq 'CNAME') { $cnames.Add(([string] $record.NameHost).TrimEnd('.')) }
                    }
                }
                default {
                    foreach ($address in [System.Net.Dns]::GetHostAddresses($hostName)) {
                        if ($address.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork) { $addresses.Add($address.IPAddressToString) }
                    }
                }
            }
            if ($addresses.Count -eq 0 -and -not $errorText) { $errorText = '没有 A 记录' }
        }
        catch {
            $exception = $_.Exception
            while ($exception.InnerException) { $exception = $exception.InnerException }
            $errorText = $exception.Message
        }
        [PSCustomObject]@{
            Host = $hostName
            Addresses = @($addresses | Select-Object -Unique)
            Cnames = @($cnames | Select-Object -Unique)
            Error = $errorText
        }
    }
    foreach ($result in @($results)) {
        $script:DnsCache[$result.Host] = $result
    }
}

function Format-DnsResult {
    param([string] $HostName)

    $result = $script:DnsCache[$HostName]
    if (-not $result) { return '' }
    if ($result.Addresses.Count -gt 0) {
        $text = @($result.Addresses | ForEach-Object { if (Test-PrivateIp $_) { "$_（私有地址）" } else { $_ } }) -join ','
        return "$HostName=$text"
    }
    "$HostName=解析失败：$($result.Error)"
}

function Get-DnsZoneRecords {
    $zones = @($script:Data.DnsZones)
    if ($zones.Count -eq 0) { return }
    Write-Log -Level INFO "Reading record sets from $($zones.Count) public DNS zones..."
    foreach ($zone in $zones) {
        $recordSets = Get-ResourceSetting -Resource $zone -Uri "$($zone.id)/recordsets?api-version=2018-05-01" -Step 'DNS 区域记录' -List
        foreach ($recordSet in @($recordSets)) {
            if ($null -eq $recordSet) { continue }
            $type = (([string] (Get-Value $recordSet 'type')) -split '/')[-1].ToUpperInvariant()
            if ($type -notin 'A', 'AAAA', 'CNAME') { continue }
            $p = Get-Value $recordSet 'properties'
            $fqdn = ([string] (Get-Value $p 'fqdn')).TrimEnd('.').ToLowerInvariant()
            [PSCustomObject]@{
                Zone = $zone
                Fqdn = $fqdn
                Type = $type
                Addresses = @(@(Get-Array $p 'ARecords' | ForEach-Object { Get-Value $_ 'ipv4Address' }) + @(Get-Array $p 'AAAARecords' | ForEach-Object { Get-Value $_ 'ipv6Address' })) | Where-Object { $_ }
                Cname = ([string] (Get-Value $p 'CNAMERecord', 'cname')).TrimEnd('.').ToLowerInvariant()
                TargetResourceId = [string] (Get-Value $p 'targetResource', 'id')
            }
        }
    }
}

function New-IpMappingRow {
    param(
        [string] $Ip,
        [string] $HostName,
        [string] $HostSource,
        [string] $Cnames,
        [object] $Source,
        [string] $SourceKind,
        [string] $Note
    )

    $pip = $script:PublicIpByAddress[$Ip]
    $ownership = if ($pip) { if ($pip.IP来源 -eq 'Public IP资源') { "Public IP 资源 $($pip.'Public IP名称')" } else { "$($pip.IP来源) $($pip.'Public IP名称')" } }
    elseif (Test-PrivateIp $Ip) { '私有地址（私有终结点或内网 DNS）' }
    elseif (-not $Source) { '外部地址（不属于列表中订阅的资源）' }
    else { '平台地址（订阅中没有对应的 Public IP 资源）' }
    $resourceName = if ($Source) { if ($SourceKind -eq 'pip') { if ($Source.关联资源名称) { $Source.关联资源名称 } else { $Source.'Public IP名称' } } else { $Source.资源名称 } } else { '' }
    [PSCustomObject][ordered]@{
        公网IP = $Ip
        IP归属 = $ownership
        域名 = $HostName
        域名来源 = $HostSource
        CNAME链 = $Cnames
        服务类型 = if ($Source) { $Source.服务类型 } else { '未匹配到订阅内资源' }
        资源名称 = $resourceName
        资源组 = if ($Source) { if ($SourceKind -eq 'pip' -and $Source.关联资源组) { $Source.关联资源组 } else { $Source.资源组 } } else { '' }
        订阅名称 = if ($Source) { $Source.订阅名称 } else { '' }
        公网状态 = if ($Source) { $Source.公网状态 } else { '' }
        是否公网可访问 = if ($Source) { $Source.是否公网可访问 } else { '' }
        同IP资源数 = 0
        说明 = $Note
        资源ID = if ($Source) { if ($SourceKind -eq 'pip') { if ($Source.关联资源ID) { $Source.关联资源ID } else { $Source.'Public IP资源ID' } } else { $Source.资源ID } } else { '' }
    }
}

function Get-IpMappingRows {
    param(
        [object[]] $PublicIpRows,
        [object[]] $EndpointRows,
        [object[]] $ZoneRecords
    )

    $rows = [ordered]@{}
    $ipResourcePairs = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $add = {
        param($Row)
        $key = "$($Row.公网IP)|$($Row.域名)|$($Row.资源ID)"
        if (-not $rows.Contains($key)) {
            $rows[$key] = $Row
            [void] $ipResourcePairs.Add("$($Row.公网IP)|$($Row.资源ID)")
        }
    }

    foreach ($pip in $PublicIpRows) {
        if (-not $pip.IP地址 -or $pip.服务类型 -eq 'Public IP前缀') { continue }
        & $add (New-IpMappingRow -Ip $pip.IP地址 -HostName $pip.DNS名称 -HostSource $(if ($pip.DNS名称) { 'Public IP DNS 标签' } else { '' }) -Source $pip -SourceKind 'pip' -Note "Public IP $($pip.'Public IP名称')")
    }

    $hostIndex = @{}
    foreach ($endpoint in $EndpointRows) {
        $hosts = @(Get-HostsFromEndpoint $endpoint.公网端点 | Select-Object -Unique)
        for ($i = 0; $i -lt $hosts.Count; $i++) {
            $hostName = $hosts[$i]
            if (-not $hostIndex.ContainsKey($hostName)) { $hostIndex[$hostName] = $endpoint }
            $hostSource = if ($endpoint.服务类型 -eq 'App Service' -and $i -gt 0) { '自定义域名' } else { '服务默认域名' }
            $dns = $script:DnsCache[$hostName]
            if (-not $dns) { continue }
            foreach ($ip in $dns.Addresses) {
                & $add (New-IpMappingRow -Ip $ip -HostName $hostName -HostSource $hostSource -Cnames ($dns.Cnames -join ' → ') -Source $endpoint -SourceKind 'endpoint' -Note '域名解析')
            }
        }
        foreach ($ip in @(($endpoint.平台公网IP -split ';') | ForEach-Object { $_.Trim() } | Where-Object { $_ })) {
            if (-not $ipResourcePairs.Contains("$ip|$($endpoint.资源ID)")) {
                & $add (New-IpMappingRow -Ip $ip -HostName ($hosts | Select-Object -First 1) -HostSource '平台 API 返回' -Source $endpoint -SourceKind 'endpoint' -Note '服务 API 返回的入站公网 IP')
            }
        }
    }

    foreach ($record in $ZoneRecords) {
        $note = "DNS 区域 $($record.Zone.name) 的 $($record.Type) 记录"
        $hostSource = "DNS 区域记录（$($record.Zone.name)）"
        if ($record.TargetResourceId) {
            $note += "，别名指向 $(Get-ResourceNameFromId $record.TargetResourceId)"
        }
        $addresses = @($record.Addresses)
        $cnameText = $record.Cname
        if ($addresses.Count -eq 0 -and $record.TargetResourceId) {
            $aliasPip = $PublicIpRows | Where-Object { $_.'Public IP资源ID' -ieq $record.TargetResourceId -and $_.IP地址 } | Select-Object -First 1
            if ($aliasPip) { $addresses = @($aliasPip.IP地址) }
        }
        if ($addresses.Count -eq 0) {
            $dns = $script:DnsCache[$record.Fqdn]
            if ($dns -and $dns.Addresses.Count -gt 0) {
                $addresses = @($dns.Addresses)
                if ($dns.Cnames) { $cnameText = $dns.Cnames -join ' → ' }
            }
            elseif ($record.Cname -and $script:DnsCache[$record.Cname] -and $script:DnsCache[$record.Cname].Addresses.Count -gt 0) {
                $targetDns = $script:DnsCache[$record.Cname]
                $addresses = @($targetDns.Addresses)
                $cnameText = (@($record.Cname) + @($targetDns.Cnames)) -join ' → '
                $note += '，按 CNAME 目标解析（该记录本身无法从公网解析）'
            }
            elseif ($dns) {
                $note += "，解析失败：$($dns.Error)"
            }
        }
        $chain = @($record.Cname) + @(($cnameText -split ' → ')) | Where-Object { $_ } | ForEach-Object { $_.ToLowerInvariant() }
        $targetEndpoint = $null
        foreach ($name in $chain) {
            if ($hostIndex.ContainsKey($name)) { $targetEndpoint = $hostIndex[$name]; break }
        }
        if (-not $targetEndpoint -and $record.TargetResourceId) {
            $targetEndpoint = $EndpointRows | Where-Object { $_.资源ID -ieq $record.TargetResourceId } | Select-Object -First 1
        }
        foreach ($ip in $addresses) {
            $pip = $script:PublicIpByAddress[$ip]
            $source = if ($pip) { $pip } elseif ($targetEndpoint) { $targetEndpoint } else { $null }
            $kind = if ($pip) { 'pip' } else { 'endpoint' }
            & $add (New-IpMappingRow -Ip $ip -HostName $record.Fqdn -HostSource $hostSource -Cnames $cnameText -Source $source -SourceKind $kind -Note $note)
        }
        if ($addresses.Count -eq 0) {
            & $add (New-IpMappingRow -Ip '' -HostName $record.Fqdn -HostSource $hostSource -Cnames $cnameText -Source $targetEndpoint -SourceKind 'endpoint' -Note $note)
        }
    }

    $result = @($rows.Values)
    $resourceCountByIp = @{}
    foreach ($group in ($result | Where-Object { $_.公网IP } | Group-Object 公网IP)) {
        $resourceCountByIp[$group.Name] = @($group.Group | Where-Object { $_.资源ID } | ForEach-Object { $_.资源ID.ToLowerInvariant() } | Select-Object -Unique).Count
    }
    foreach ($row in $result) {
        if ($row.公网IP) { $row.同IP资源数 = $resourceCountByIp[$row.公网IP] }
    }
    $result | Sort-Object @{ Expression = { if ($_.公网IP) { 0 } else { 1 } } }, @{ Expression = { $ip = $null; if ([System.Net.IPAddress]::TryParse($_.公网IP, [ref] $ip)) { $bytes = $ip.GetAddressBytes(); [string]::Join('.', ($bytes | ForEach-Object { '{0:D3}' -f $_ })) } else { $_.公网IP } } }, 域名, 资源名称
}

#endregion

#region Workbook

function Get-SummaryRows {
    param(
        [object[]] $Rows,
        [string] $Source,
        [switch] $BySubscription
    )

    $groupProperties = if ($BySubscription) { @('订阅名称', '服务类型') } else { @('服务类型') }
    foreach ($group in ($Rows | Group-Object -Property $groupProperties | Sort-Object Name)) {
        $first = $group.Group[0]
        $row = [ordered]@{}
        if ($BySubscription) { $row['订阅名称'] = $first.订阅名称 }
        $row['数据来源'] = $Source
        $row['服务类型'] = $first.服务类型
        foreach ($status in $script:StatusOrder) {
            $row[$status] = @($group.Group | Where-Object 公网状态 -eq $status).Count
        }
        $row['合计'] = $group.Count
        $row['公网可访问(是)'] = @($group.Group | Where-Object 是否公网可访问 -eq '是').Count
        [PSCustomObject] $row
    }
}

function Get-LegendRows {
    @(
        @{ 项目 = '数据来源'; 说明 = "Azure CLI 当前云 $($script:CloudName)，Resource Graph 批量查询 + ARM REST 读取 Resource Graph 中没有的网络配置。只读，不会修改任何资源，也不会向端点发送流量。生成时间 $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')。" },
        @{ 项目 = 'Public IP明细'; 说明 = '订阅中每个 Public IP 资源和 Public IP 前缀一行，列出它挂在哪个资源上（VM、LB、AKS、AppGW、VPN 网关、NAT 网关、APIM 等）以及开放的端口或监听器。' },
        @{ 项目 = '公网端点明细'; 说明 = 'PaaS 服务一行一个资源。这些服务使用平台的公网地址，不会在订阅里生成 Public IP 资源，所以按公网访问开关和防火墙规则判断。公网IP 列合并了服务 API 返回的 IP 和所有域名的 DNS 解析结果。' },
        @{ 项目 = '公网IP对照表'; 说明 = '每个“公网 IP + 域名 + 资源”组合一行。来源包括：Public IP 资源及其 DNS 标签；App Service、APIM、ASE、ACI 的 API 返回的 IP；所有服务默认域名和自定义域名的 DNS 解析结果；订阅中公共 DNS 区域的 A/AAAA/CNAME/别名记录。同IP资源数大于 1 表示多个资源共用这个平台地址（例如同一个存储或 App Service 扩展单元）。' },
        @{ 项目 = 'IP归属'; 说明 = '“Public IP 资源”表示该 IP 是订阅里的专用 Public IP；“平台地址”表示 IP 属于 Azure 平台（PaaS 网关或扩展单元），订阅中没有对应的 Public IP 资源，平台维护时可能变化，应以域名为准；“私有地址”表示 DNS 返回了私有终结点地址，通常是用了内网 DNS；“外部地址”表示 DNS 区域里的记录指向了列表订阅以外的地址。' },
        @{ 项目 = $script:StatusOpen; 说明 = '任何公网地址都能连到该端点（仍可能需要密钥或身份认证）。' },
        @{ 项目 = $script:StatusRestricted; 说明 = '公网端点存在，但只允许白名单 IP、服务标记、授权 IP 段或“允许 Azure 服务”访问。' },
        @{ 项目 = $script:StatusClosed; 说明 = '没有公网入站路径：已禁用公网访问、只允许 VNet/私有终结点、内部模式，或 NSG 没有放通公网。' },
        @{ 项目 = $script:StatusOutboundOnly; 说明 = '公网 IP 只用于出站（NAT 网关、LB 出站规则、AKS 出站 IP），不接收入站连接。' },
        @{ 项目 = $script:StatusIdle; 说明 = 'Public IP 没有关联任何资源，仍然计费，可考虑回收。' },
        @{ 项目 = $script:StatusUnallocated; 说明 = 'Public IP 已关联资源，但当前没有分配地址（例如动态 IP 的 VM 已停止）。' },
        @{ 项目 = $script:StatusUnknown; 说明 = '读取配置失败或资源类型无法自动判断，需要人工确认，详见“错误明细”。' },
        @{ 项目 = '是否公网可访问'; 说明 = ('“{0}”和“{1}”记为“是”，其他记为“否”，与原有统计表的“是/否”口径一致。' -f $script:StatusOpen, $script:StatusRestricted) },
        @{ 项目 = 'VM 的 NSG 判断'; 说明 = '同时看网卡和子网上的 NSG，两层都放通才算开放。只统计允许规则，没有计算优先级更高的拒绝规则；精确结果请在门户查看“有效安全规则”。' },
        @{ 项目 = '已知限制'; 说明 = 'NSG 只统计允许规则，没有计算优先级更高的拒绝规则；AKS 服务的 loadBalancerSourceRanges 通过节点 NSG 生效，LB 行未细算；防火墙 DNAT 规则中的 IP 组不展开；Batch 池节点的具体 IP 需在 Batch 数据面查看；经典部署资源需人工确认开放端口。' }
    ) | ForEach-Object { [PSCustomObject][ordered]@{ 项目 = $_.项目; 说明 = $_.说明 } }
}

function ConvertTo-SafeCellValue {
    param([object] $Value)

    if ($Value -isnot [string]) { return $Value }
    $text = $Value
    if ($text.Length -gt 32000) { $text = $text.Substring(0, 32000) + '…（已截断）' }
    if ($text.StartsWith('=')) { $text = " $text" }
    $text
}

function Export-Workbook {
    param(
        [System.Collections.Specialized.OrderedDictionary] $Sheets,
        [string] $Path
    )

    $useExcel = [bool] (Get-Module -ListAvailable -Name ImportExcel)
    if (-not $useExcel) {
        $folder = Join-Path (Split-Path -Parent $Path) ([System.IO.Path]::GetFileNameWithoutExtension($Path) + '-csv')
        New-Item -ItemType Directory -Path $folder -Force | Out-Null
        $index = 0
        foreach ($name in $Sheets.Keys) {
            $index++
            @($Sheets[$name]) | Export-Csv -LiteralPath (Join-Path $folder ('{0:D2}-{1}.csv' -f $index, $name)) -NoTypeInformation -Encoding utf8BOM
        }
        Write-Log -Level WARN "ImportExcel module is not installed (Install-Module ImportExcel -Scope CurrentUser). Sheets were written as CSV files to $folder"
        return $folder
    }

    Import-Module ImportExcel -ErrorAction Stop
    $outputDirectory = Split-Path -Parent $Path
    if (-not (Test-Path -LiteralPath $outputDirectory -PathType Container)) {
        New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
    }
    foreach ($name in $Sheets.Keys) {
        $rows = @($Sheets[$name] | ForEach-Object {
                $safe = [ordered]@{}
                foreach ($property in $_.PSObject.Properties) { $safe[$property.Name] = ConvertTo-SafeCellValue $property.Value }
                [PSCustomObject] $safe
            })
        $rows | Export-Excel -Path $Path -WorksheetName $name -AutoSize -MaxAutoSizeRows 300 -FreezeTopRow -BoldTopRow -AutoFilter -NoNumberConversion '*'
    }
    $package = Open-ExcelPackage -Path $Path
    try {
        foreach ($worksheet in $package.Workbook.Worksheets) {
            if (-not $worksheet.Dimension) { continue }
            for ($column = 1; $column -le $worksheet.Dimension.End.Column; $column++) {
                if ($worksheet.Column($column).Width -gt 60) { $worksheet.Column($column).Width = 60 }
            }
        }
    }
    finally {
        Close-ExcelPackage -ExcelPackage $package
    }
    $Path
}

function Get-EmptySheetRow {
    param([string] $Message)

    [PSCustomObject][ordered]@{ 说明 = $Message }
}

#endregion

#region Cache

function Write-JsonFile {
    param(
        [string] $Path,
        [object] $Value
    )

    $timer = [System.Diagnostics.Stopwatch]::StartNew()
    $json = ConvertTo-Json -InputObject $Value -Depth 64 -Compress
    [System.IO.File]::WriteAllText($Path, $json, [System.Text.UTF8Encoding]::new($false))
    Write-Log "写入缓存 $([System.IO.Path]::GetFileName($Path))：$([math]::Round($json.Length / 1MB, 2)) MB，$([int]$timer.ElapsedMilliseconds) ms"
}

function Read-JsonFile {
    param([string] $Path)

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        throw "缓存文件不存在：$Path"
    }
    $timer = [System.Diagnostics.Stopwatch]::StartNew()
    $value = [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8) | ConvertFrom-Json -Depth 100
    Write-Log "读取缓存 $([System.IO.Path]::GetFileName($Path))：$([int]$timer.ElapsedMilliseconds) ms"
    , $value
}

# Saves the collected data. Called after collection and again at the end so REST
# responses gathered during processing are kept even if a later step fails.
function Save-Cache {
    param([object[]] $Subscriptions)

    if ($script:CacheMode -ne 'write' -or -not $script:CacheDir) { return }
    try {
        New-Item -ItemType Directory -Path $script:CacheDir -Force | Out-Null
        $tenantMap = [ordered]@{}
        foreach ($subscription in $Subscriptions) {
            $tenantMap[$subscription.SubscriptionId] = $script:TenantBySubscription[(Get-Key $subscription.SubscriptionId)]
        }
        $scriptHash = try { (Get-FileHash -LiteralPath $PSCommandPath -Algorithm SHA256).Hash.Substring(0, 12) } catch { '' }
        Write-JsonFile -Path (Join-Path $script:CacheDir 'meta.json') -Value ([ordered]@{
                schemaVersion = $script:CacheSchemaVersion
                collectedAt = $script:CollectedAt
                scriptHash = $scriptHash
                cloudName = $script:CloudName
                armEndpoint = $script:ArmEndpoint
                subscriptions = @($Subscriptions)
                tenantBySubscription = $tenantMap
                failedSubscriptionIds = @($script:FailedSubscriptionIds)
                collectionIssues = @($script:CollectionIssues)
            })
        $graph = [ordered]@{}
        foreach ($name in $script:Data.Keys) { $graph[$name] = @($script:Data[$name]) }
        Write-JsonFile -Path (Join-Path $script:CacheDir 'resourcegraph.json') -Value $graph
        Write-JsonFile -Path (Join-Path $script:CacheDir 'rest.json') -Value @($script:RestCache.Values)
        Write-JsonFile -Path (Join-Path $script:CacheDir 'dns.json') -Value @($script:DnsCache.Values)
    }
    catch {
        Write-Log -Level WARN "保存缓存失败：$($_.Exception.Message)"
    }
}

function Import-Cache {
    param([string] $Path)

    $directory = (Resolve-Path -LiteralPath $Path).ProviderPath
    $meta = Read-JsonFile (Join-Path $directory 'meta.json')
    if ([int] $meta.schemaVersion -ne $script:CacheSchemaVersion) {
        throw "缓存格式版本 $($meta.schemaVersion) 与脚本要求的 $($script:CacheSchemaVersion) 不一致，请重新采集。"
    }
    $script:CloudName = [string] $meta.cloudName
    $script:ArmEndpoint = [string] $meta.armEndpoint
    $script:CollectedAt = [string] $meta.collectedAt
    $script:TenantBySubscription = @{}
    foreach ($property in $meta.tenantBySubscription.PSObject.Properties) {
        $script:TenantBySubscription[(Get-Key $property.Name)] = [string] $property.Value
    }
    foreach ($id in @(Get-Array $meta 'failedSubscriptionIds')) { [void] $script:FailedSubscriptionIds.Add([string] $id) }
    foreach ($issue in @(Get-Array $meta 'collectionIssues')) { $script:Issues.Add($issue) }

    $graph = Read-JsonFile (Join-Path $directory 'resourcegraph.json')
    $script:Data = @{}
    foreach ($name in $script:Queries.Keys) {
        $property = $graph.PSObject.Properties[$name]
        if ($property) {
            $script:Data[$name] = @(Get-Array $property.Value)
        }
        else {
            $script:Data[$name] = @()
            Add-Issue -Step '读取缓存' -Message "缓存中没有 Resource Graph 查询 $name（可能是脚本新增的查询），这部分结果为空，请重新采集。"
        }
        Write-Log "缓存 $name：$(@($script:Data[$name]).Count) 行"
    }
    foreach ($entry in @(Get-Array (Read-JsonFile (Join-Path $directory 'rest.json')))) { $script:RestCache[[string] $entry.key] = $entry }
    foreach ($entry in @(Get-Array (Read-JsonFile (Join-Path $directory 'dns.json')))) {
        $script:DnsCache[[string] $entry.Host] = [PSCustomObject]@{
            Host = [string] $entry.Host; Addresses = @(Get-Array $entry 'Addresses'); Cnames = @(Get-Array $entry 'Cnames'); Error = [string] $entry.Error
        }
    }
    Write-Log -Level INFO "已读取缓存 $directory（采集时间 $($meta.collectedAt)，$(@($meta.subscriptions).Count) 个订阅，$($script:RestCache.Count) 个 REST 响应，$($script:DnsCache.Count) 个域名）"
    @(Get-Array $meta 'subscriptions' | ForEach-Object { [PSCustomObject]@{ SubscriptionName = [string] $_.SubscriptionName; SubscriptionId = [string] $_.SubscriptionId } })
}

#endregion

#region Main

$script:CollectedAt = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
$script:Data = @{}
$resolvedInputPath = $null
if ($PSCmdlet.ParameterSetName -eq 'Collect') {
    $resolvedInputPath = (Resolve-Path -LiteralPath $InputPath).ProviderPath
    if (-not (Test-Path -LiteralPath $resolvedInputPath -PathType Leaf)) {
        throw 'InputPath must be a CSV file.'
    }
}
$resolvedOutputPath = Resolve-InventoryOutputPath -OutputPath $OutputPath -InputPath $resolvedInputPath
$script:LogFile = if ($LogPath) { $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($LogPath) } else { [System.IO.Path]::ChangeExtension($resolvedOutputPath, '.log') }
New-Item -ItemType Directory -Path (Split-Path -Parent $script:LogFile) -Force | Out-Null
$importExcel = Get-Module -ListAvailable -Name ImportExcel | Sort-Object Version -Descending | Select-Object -First 1
Write-Log "脚本 $PSCommandPath，模式 $($PSCmdlet.ParameterSetName)"
Write-Log "PowerShell $($PSVersionTable.PSVersion)，$($PSVersionTable.OS)，ImportExcel $(if ($importExcel) { $importExcel.Version } else { '未安装' })"
Write-Log "参数：InputPath=$resolvedInputPath；SubscriptionId=$($SubscriptionId -join ',')；FromCache=$FromCache；OutputPath=$resolvedOutputPath；DnsServer=$DnsServer；DnsOverHttpsUrl=$DnsOverHttpsUrl；SkipDnsResolution=$SkipDnsResolution；CachePath=$CachePath"
Write-Log -Level INFO "Debug log: $($script:LogFile)"

$subscriptions = @()
$exitMessage = $null
try {
    if ($PSCmdlet.ParameterSetName -eq 'Cache') {
        Start-Step '读取缓存'
        $script:CacheMode = 'read'
        $subscriptions = @(Import-Cache -Path $FromCache)
        Write-Log -Level INFO "Azure cloud (from cache): $($script:CloudName) ($($script:ArmEndpoint))"
    }
    elseif ($PSCmdlet.ParameterSetName -eq 'Subscription') {
        Start-Step '读取订阅参数'
        $subscriptions = @(foreach ($id in @($SubscriptionId | ForEach-Object { $_ -split '[,;\s]+' } | Where-Object { $_ })) {
                ConvertTo-InventorySubscription -SubscriptionName $id -SubscriptionId $id `
                    -ErrorMessage "Invalid SubscriptionId '$id': supply a non-empty GUID (xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx)."
            })
        $subscriptions = @($subscriptions | Sort-Object SubscriptionId -Unique)
        if ($subscriptions.Count -eq 0) {
            throw 'SubscriptionId must contain at least one subscription ID.'
        }
        Write-Log "订阅参数 $($subscriptions.Count) 个：$(@($subscriptions | ForEach-Object SubscriptionId) -join ', ')"
    }
    else {
        Start-Step '读取订阅列表'
        $inputRows = @(Import-Csv -LiteralPath $resolvedInputPath -Encoding utf8)
        if ($inputRows.Count -eq 0) {
            throw 'Input CSV must contain a header and at least one subscription row.'
        }
        $columns = @($inputRows[0].PSObject.Properties.Name)
        if ($columns.Count -ne 2 -or $columns[0] -cne 'SubscriptionName' -or $columns[1] -cne 'SubscriptionId') {
            throw 'Input CSV must have exactly two columns, in order: SubscriptionName, SubscriptionId.'
        }
        $subscriptions = @(for ($index = 0; $index -lt $inputRows.Count; $index++) {
                ConvertTo-InventorySubscription -SubscriptionName ([string] $inputRows[$index].($columns[0])) `
                    -SubscriptionId ([string] $inputRows[$index].($columns[1])) `
                    -ErrorMessage "Invalid CSV data row $($index + 1): supply a subscription name and a non-empty GUID (xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx)."
            })
        $duplicateSubscriptionIds = @($subscriptions | Group-Object SubscriptionId | Where-Object Count -gt 1)
        if ($duplicateSubscriptionIds.Count -gt 0) {
            throw "Input CSV contains duplicate subscription IDs. Each subscription must appear exactly once. Duplicate IDs: $($duplicateSubscriptionIds.Name -join ', ')"
        }
        Write-Log "订阅列表 $($subscriptions.Count) 个"
    }
    foreach ($subscription in $subscriptions) {
        $script:SubscriptionNames[(Get-Key $subscription.SubscriptionId)] = $subscription.SubscriptionName
    }
    if (-not $importExcel) {
        Write-Log -Level WARN 'ImportExcel module is not installed. Results will be written as CSV files instead of an .xlsx workbook.'
    }
    if (-not $SkipDnsResolution -and -not (Get-Command Resolve-DnsName -ErrorAction SilentlyContinue) -and $DnsServer) {
        Write-Log -Level WARN "Resolve-DnsName is not available on this platform; DnsServer $DnsServer is skipped and DNS over HTTPS is tried first."
    }

    if ($script:CacheMode -ne 'read') {
        Start-Step '检查 Azure CLI 登录'
        Confirm-InventoryAzureCli
        $cloud = Invoke-InventoryAzJson -Arguments @('cloud', 'show')
        $script:CloudName = [string] $cloud.name
        $script:ArmEndpoint = ([string] $cloud.endpoints.resourceManager).TrimEnd('/')
        Write-Log -Level INFO "Azure CLI cloud: $($script:CloudName) ($($script:ArmEndpoint))"

        $accounts = @(Invoke-InventoryAzJson -Arguments @('account', 'list', '--all'))
        Write-Log "Azure CLI 返回 $($accounts.Count) 个账户条目"
        $script:TenantBySubscription = @{}
        foreach ($account in $accounts) {
            $accountCloud = [string] (Get-Value $account 'cloudName')
            if (-not $accountCloud) { $accountCloud = [string] (Get-Value $account 'environmentName') }
            if ($accountCloud -eq $script:CloudName -and (Get-Value $account 'id')) {
                $script:TenantBySubscription[(Get-Key $account.id)] = [string] $account.tenantId
                foreach ($subscription in $subscriptions) {
                    if ($subscription.SubscriptionName -eq $subscription.SubscriptionId -and (Get-Key $subscription.SubscriptionId) -eq (Get-Key $account.id) -and $account.name) {
                        $subscription.SubscriptionName = [string] $account.name
                        $script:SubscriptionNames[(Get-Key $subscription.SubscriptionId)] = [string] $account.name
                    }
                }
            }
        }
        $reachable = [System.Collections.Generic.List[object]]::new()
        foreach ($subscription in $subscriptions) {
            $tenantId = $script:TenantBySubscription[(Get-Key $subscription.SubscriptionId)]
            if (-not $tenantId) {
                Add-Issue -SubscriptionId $subscription.SubscriptionId -Step '订阅检查' -Message "当前 Azure CLI 登录（$($script:CloudName)）下找不到此订阅，请确认账号和权限。" -SubscriptionFailed
                continue
            }
            $reachable.Add([PSCustomObject]@{ SubscriptionId = $subscription.SubscriptionId; TenantId = $tenantId })
        }
        $script:TenantGroups = @($reachable | Group-Object TenantId | ForEach-Object {
                $group = $_
                try {
                    [void] (Get-ArmToken -TenantId $group.Name)
                    Write-Log "租户 $($group.Name)：已获取访问令牌，$($group.Count) 个订阅"
                    [PSCustomObject]@{ TenantId = $group.Name; SubscriptionIds = @($group.Group.SubscriptionId) }
                }
                catch {
                    foreach ($subscriptionId in $group.Group.SubscriptionId) {
                        Add-Issue -SubscriptionId $subscriptionId -Step '获取访问令牌' -Message "租户 $($group.Name)：$($_.Exception.Message)" -SubscriptionFailed
                    }
                }
            })
        Write-Log -Level INFO "Subscriptions: $($subscriptions.Count) requested, $(@($script:TenantGroups | ForEach-Object { $_.SubscriptionIds }).Count) reachable across $($script:TenantGroups.Count) tenant(s)."

        $script:CacheMode = 'write'
        $script:CacheDir = if ($CachePath) { $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($CachePath) }
        else { Join-Path (Split-Path -Parent $resolvedOutputPath) ([System.IO.Path]::GetFileNameWithoutExtension($resolvedOutputPath) + '-cache') }

        Start-Step 'Resource Graph 查询'
        foreach ($name in $script:Queries.Keys) {
            $script:Data[$name] = if ($script:TenantGroups.Count -gt 0) { @(Get-InventoryData -Name $name -Query $script:Queries[$name]) } else { @() }
        }
        $script:CollectionIssues = @($script:Issues.ToArray())
        Save-Cache -Subscriptions $subscriptions
    }

    Start-Step '建立索引'
    $script:NicByIpConfig = @{}
    $script:NicById = @{}
    foreach ($row in $script:Data.NicIpConfigs) {
        $script:NicByIpConfig[(Get-Key $row.ipcId)] = $row
        if (-not $script:NicById.ContainsKey((Get-Key $row.nicId))) { $script:NicById[(Get-Key $row.nicId)] = $row }
    }
    $script:SubnetNsg = @{}
    foreach ($row in $script:Data.SubnetNsgs) { $script:SubnetNsg[(Get-Key $row.subnetId)] = $row.nsgId }
    $script:NsgRules = @{}
    foreach ($row in $script:Data.NsgRules) {
        $key = Get-Key $row.nsgId
        if (-not $script:NsgRules.ContainsKey($key)) { $script:NsgRules[$key] = [System.Collections.Generic.List[object]]::new() }
        $script:NsgRules[$key].Add($row)
    }
    $script:LoadBalancerById = @{}
    foreach ($row in $script:Data.LoadBalancers) { $script:LoadBalancerById[(Get-Key $row.id)] = $row }
    $script:AppGatewayById = @{}
    foreach ($row in $script:Data.ApplicationGateways) { $script:AppGatewayById[(Get-Key $row.id)] = $row }
    $script:VnetGatewayById = @{}
    foreach ($row in $script:Data.VirtualNetworkGateways) { $script:VnetGatewayById[(Get-Key $row.id)] = $row }
    $script:AksByNodeResourceGroup = @{}
    foreach ($row in $script:Data.AksClusters) {
        if ($row.nodeResourceGroup) { $script:AksByNodeResourceGroup["$(Get-Key $row.subscriptionId)|$(Get-Key $row.nodeResourceGroup)"] = $row }
    }
    $script:ApimByPublicIpId = @{}
    foreach ($row in $script:Data.ApiManagement) {
        if ($row.publicIpId) { $script:ApimByPublicIpId[(Get-Key $row.publicIpId)] = $row }
    }
    $script:AseById = @{}
    foreach ($row in $script:Data.AppServiceEnvironments) { $script:AseById[(Get-Key $row.id)] = $row }
    $script:ManagedRgOwner = @{}
    foreach ($row in $script:Data.ManagedResourceGroups) { $script:ManagedRgOwner["$(Get-Key $row.subscriptionId)|$(Get-Key $row.name)"] = [string] $row.managedBy }
    $script:FirewallById = @{}
    foreach ($row in $script:Data.AzureFirewalls) { $script:FirewallById[(Get-Key $row.id)] = $row }
    $script:FirewallPolicyRules = @{}
    $script:ContainerAppEnvironmentById = @{}
    foreach ($row in $script:Data.ContainerAppEnvironments) { $script:ContainerAppEnvironmentById[(Get-Key $row.id)] = $row }
    Write-Log "索引：网卡 IP 配置 $($script:NicByIpConfig.Count)，NSG $($script:NsgRules.Count)，LB $($script:LoadBalancerById.Count)，托管资源组 $($script:ManagedRgOwner.Count)"

    Start-Step 'Public IP 归属'
    Write-Log -Level INFO 'Mapping Public IP owners...'
    $publicIpRows = @(Get-PublicIpRows | Sort-Object 订阅名称, 服务类型, 资源组, 'Public IP名称')
    Write-Log "Public IP 行数 $($publicIpRows.Count)"

    Start-Step '公网端点'
    Write-Log -Level INFO 'Evaluating PaaS public endpoints...'
    $endpointRows = @(Get-EndpointRows | Sort-Object 订阅名称, 服务类型, 资源组, 资源名称)
    Write-Log "公网端点行数 $($endpointRows.Count)"

    $script:PublicIpByAddress = @{}
    foreach ($row in $publicIpRows) {
        if ($row.IP地址 -and $row.服务类型 -ne 'Public IP前缀' -and -not $script:PublicIpByAddress.ContainsKey($row.IP地址)) {
            $script:PublicIpByAddress[$row.IP地址] = $row
        }
    }
    Start-Step 'DNS 区域记录'
    $zoneRecords = @(Get-DnsZoneRecords)
    Write-Log "DNS 区域记录 $($zoneRecords.Count) 条"

    if (-not $SkipDnsResolution) {
        Start-Step 'DNS 解析'
        $hostNames = @($endpointRows | ForEach-Object { Get-HostsFromEndpoint $_.公网端点 }) +
            @($zoneRecords | Where-Object { @($_.Addresses).Count -eq 0 -and $_.Fqdn -and -not $_.Fqdn.StartsWith('*') } | ForEach-Object Fqdn) +
            @($zoneRecords | Where-Object { $_.Cname } | ForEach-Object Cname)
        $hostNames = @($hostNames | Where-Object { $_ } | Select-Object -Unique)
        $pendingHosts = @($hostNames | Where-Object { -not $script:DnsCache.ContainsKey($_) })
        Write-Log "需要的域名 $($hostNames.Count) 个，缓存中已有 $($hostNames.Count - $pendingHosts.Count) 个"
        if ($pendingHosts.Count -gt 0) {
            $resolver = Select-DnsMethod
            Write-Log "DNS 解析方式：$($resolver.Label)"
            $timer = [System.Diagnostics.Stopwatch]::StartNew()
            Resolve-HostNames -HostNames $pendingHosts -Resolver $resolver
            Write-Log "解析 $($pendingHosts.Count) 个域名用时 $([int]$timer.Elapsed.TotalSeconds) 秒"
        }
        elseif ($hostNames.Count -gt 0) {
            Write-Log -Level INFO 'All host names were found in the cache; no DNS queries needed.'
        }
        $failedHosts = @($hostNames | Where-Object { $script:DnsCache[$_] -and @($script:DnsCache[$_].Addresses).Count -eq 0 })
        foreach ($hostName in $failedHosts) { Write-Log "域名解析失败：$hostName → $($script:DnsCache[$hostName].Error)" }
        if ($failedHosts.Count -gt 0) { Write-Log -Level INFO "$($failedHosts.Count) of $($hostNames.Count) host names could not be resolved (details in the log)." }
        foreach ($row in $endpointRows) {
            $hosts = @(Get-HostsFromEndpoint $row.公网端点 | Select-Object -Unique)
            $row.DNS解析IP = Join-Text -Items @($hosts | ForEach-Object { Format-DnsResult $_ }) -Max 20
            $resolved = @($hosts | ForEach-Object { $result = $script:DnsCache[$_]; if ($result) { $result.Addresses } }) | Where-Object { -not (Test-PrivateIp $_) }
            $platform = @(($row.平台公网IP -split ';') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
            $row.公网IP = Join-Text -Items (@($platform) + @($resolved))
        }
    }

    Start-Step '公网 IP 对照表'
    Write-Log -Level INFO 'Building public IP mapping...'
    $ipMappingRows = @(Get-IpMappingRows -PublicIpRows $publicIpRows -EndpointRows $endpointRows -ZoneRecords $zoneRecords)
    $uniquePublicIps = @($ipMappingRows | Where-Object { $_.公网IP -and -not (Test-PrivateIp $_.公网IP) } | ForEach-Object 公网IP | Select-Object -Unique)
    Write-Log "对照表 $($ipMappingRows.Count) 行，去重公网 IP $($uniquePublicIps.Count) 个"

    Start-Step '汇总'
    $coverageRows = @(foreach ($subscription in $subscriptions) {
            $id = $subscription.SubscriptionId
            $subscriptionIssues = @($script:Issues | Where-Object 订阅ID -eq $id)
            [PSCustomObject][ordered]@{
                订阅名称 = $subscription.SubscriptionName
                订阅ID = $id
                租户ID = $script:TenantBySubscription[(Get-Key $id)]
                采集状态 = if ($script:FailedSubscriptionIds.Contains($id)) { '失败' } elseif ($subscriptionIssues.Count -gt 0) { '部分失败' } else { '成功' }
                采集时间 = $script:CollectedAt
                'Public IP行数' = @($publicIpRows | Where-Object 订阅ID -eq $id).Count
                公网端点行数 = @($endpointRows | Where-Object 订阅ID -eq $id).Count
                '公网IP数(去重)' = @($ipMappingRows | Where-Object { $_.订阅名称 -eq $subscription.SubscriptionName -and $_.公网IP -and -not (Test-PrivateIp $_.公网IP) } | ForEach-Object 公网IP | Select-Object -Unique).Count
                问题数 = $subscriptionIssues.Count
            }
        })

    $summaryByService = @(
        Get-SummaryRows -Rows $publicIpRows -Source 'Public IP'
        Get-SummaryRows -Rows $endpointRows -Source '公网端点'
    )
    $summaryBySubscription = @(
        Get-SummaryRows -Rows $publicIpRows -Source 'Public IP' -BySubscription
        Get-SummaryRows -Rows $endpointRows -Source '公网端点' -BySubscription
    ) | Sort-Object 订阅名称, 数据来源, 服务类型

    $sheets = [ordered]@{
        '汇总-按服务' = if ($summaryByService) { $summaryByService } else { @(Get-EmptySheetRow '没有数据') }
        '汇总-按订阅' = if ($summaryBySubscription) { @($summaryBySubscription) } else { @(Get-EmptySheetRow '没有数据') }
        '公网IP对照表' = if ($ipMappingRows) { $ipMappingRows } else { @(Get-EmptySheetRow '没有找到公网 IP') }
        'Public IP明细' = if ($publicIpRows) { $publicIpRows } else { @(Get-EmptySheetRow '没有找到 Public IP 资源') }
        '公网端点明细' = if ($endpointRows) { $endpointRows } else { @(Get-EmptySheetRow '没有找到 PaaS 公网端点') }
        '采集情况' = if ($coverageRows) { $coverageRows } else { @(Get-EmptySheetRow '没有订阅') }
        '错误明细' = if ($script:Issues.Count -gt 0) { $script:Issues.ToArray() } else { @(Get-EmptySheetRow '没有错误') }
        '说明' = @(Get-LegendRows)
    }

    Start-Step '写入 Excel'
    $written = Export-Workbook -Sheets $sheets -Path $resolvedOutputPath
    Write-Log -Level INFO "Exported $($publicIpRows.Count) Public IP rows, $($endpointRows.Count) endpoint rows and $($ipMappingRows.Count) IP mapping rows ($($uniquePublicIps.Count) unique public IPs) for $($subscriptions.Count) subscriptions to $written$(if ($script:CacheMode -eq 'read') { ' (rebuilt from cache)' })"

    if ($script:FailedSubscriptionIds.Count -gt 0) {
        $exitMessage = "$($script:FailedSubscriptionIds.Count) subscription(s) failed. Partial results and error details were saved to $written"
    }
    elseif ($script:Issues.Count -gt 0) {
        Write-Log -Level WARN "$($script:Issues.Count) resource setting(s) could not be read; affected rows are marked $($script:StatusUnknown). See the 错误明细 sheet."
    }
}
catch {
    Write-Log -Level ERROR "运行失败（步骤：$($script:CurrentStep)）：$($_.Exception.Message)"
    if ($_.InvocationInfo -and $_.InvocationInfo.ScriptLineNumber) {
        Write-Log -Level ERROR "位置：第 $($_.InvocationInfo.ScriptLineNumber) 行：$($_.InvocationInfo.Line.Trim())"
    }
    Write-Log -Level ERROR "调用栈：$($_.ScriptStackTrace -replace '\r?\n', ' <- ')"
    throw
}
finally {
    Save-Cache -Subscriptions $subscriptions
    Write-Log "步骤结束，用时 $([math]::Round($script:StepTimer.Elapsed.TotalSeconds, 1)) 秒"
    $script:CurrentStep = '结束'
    Write-Log -Level INFO ("Total {0:N0}s, {1} ARM requests ({2} retries), {3} issue(s). Log: {4}{5}" -f $script:RunTimer.Elapsed.TotalSeconds, $script:ArmCallCount, $script:ArmRetryCount, $script:Issues.Count, $script:LogFile, $(if ($script:CacheMode -eq 'write') { "; cache: $($script:CacheDir)" } else { '' }))
}

if ($exitMessage) {
    throw $exitMessage
}

#endregion

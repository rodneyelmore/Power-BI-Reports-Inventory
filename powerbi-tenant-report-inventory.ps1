[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$ConfigPath,

    [Parameter(Mandatory = $false)]
    [string]$TenantId,

    [Parameter(Mandatory = $false)]
    [string]$ClientId,

    [Parameter(Mandatory = $false)]
    [securestring]$ClientSecret,

    [Parameter(Mandatory = $false)]
    [string]$OutputPath = ".\powerbi_report_lineage.csv",

    [Parameter(Mandatory = $false)]
    [string]$LogPath = ".\powerbi_export_$(Get-Date -Format 'yyyyMMdd_HHmmss').log",

    [Parameter(Mandatory = $false)]
    [string]$MetricsPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# ============================================
# GLOBAL API METRICS AND LOGGING STATE
# ============================================
$script:ApiMetrics = [ordered]@{
    TotalRequests        = 0
    SuccessfulRequests   = 0
    FailedRequests       = 0
    ThrottledRequests    = 0
    RetryAttempts        = 0
    TotalWaitSeconds     = 0
    RequestsByEndpoint   = @{}
    ThrottleEventsByTime = @()
    StartTime            = [DateTime]::UtcNow
    EndTime              = $null
}

if (-not $MetricsPath) {
    $MetricsPath = (Join-Path (Split-Path -Path $OutputPath) "powerbi_export_metrics.json")
}

# ============================================
# LOGGING AND METRICS FUNCTIONS
# ============================================
function Write-LogMessage {
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet('INFO', 'WARNING', 'ERROR', 'DEBUG')]
        [string]$Level,

        [Parameter(Mandatory = $true)]
        [string]$Message
    )

    $timestamp = [DateTime]::UtcNow.ToString('o')
    $logEntry = "[$timestamp] [$Level] $Message"
    
    Add-Content -Path $script:LogPath -Value $logEntry -Encoding UTF8
    
    switch ($Level) {
        'INFO'    { Write-Host $logEntry -ForegroundColor Green }
        'WARNING' { Write-Host $logEntry -ForegroundColor Yellow }
        'ERROR'   { Write-Host $logEntry -ForegroundColor Red }
        'DEBUG'   { if ($DebugPreference -ne 'SilentlyContinue') { Write-Host $logEntry -ForegroundColor Cyan } }
    }
}

function ConvertFrom-SecureStringToPlainText {
    param(
        [Parameter(Mandatory = $true)]
        [securestring]$SecureText
    )

    $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($SecureText)
    try {
        return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
    }
    finally {
        [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
    }
}

function Read-ConfigFile {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    if (-not (Test-Path -Path $Path)) {
        throw "Config file not found: $Path"
    }

    $raw = Get-Content -Path $Path -Raw
    if ([string]::IsNullOrWhiteSpace($raw)) {
        throw "Config file is empty: $Path"
    }

    return $raw | ConvertFrom-Json
}

function Resolve-ConnectionSettings {
    param(
        [string]$ConfigPath,
        [string]$TenantId,
        [string]$ClientId,
        [securestring]$ClientSecret,
        [string]$OutputPath
    )

    $cfg = $null
    if ($ConfigPath) {
        $cfg = Read-ConfigFile -Path $ConfigPath
    }

    if (-not $TenantId) {
        $TenantId = $cfg.tenantId
    }
    if (-not $ClientId) {
        $ClientId = $cfg.clientId
    }
    if (-not $OutputPath -or $OutputPath -eq ".\powerbi_report_lineage.csv") {
        if ($cfg.outputPath) {
            $OutputPath = [string]$cfg.outputPath
        }
    }

    if (-not $TenantId) {
        $TenantId = Read-Host "Enter Tenant ID (GUID)"
    }
    if (-not $ClientId) {
        $ClientId = Read-Host "Enter Service Principal Client ID (App ID)"
    }

    $secretText = $null
    if ($ClientSecret) {
        $secretText = ConvertFrom-SecureStringToPlainText -SecureText $ClientSecret
    }
    elseif ($cfg.clientSecret) {
        $secretText = [string]$cfg.clientSecret
    }
    else {
        $runtimeSecret = Read-Host "Enter Service Principal Client Secret" -AsSecureString
        $secretText = ConvertFrom-SecureStringToPlainText -SecureText $runtimeSecret
    }

    if (-not $TenantId -or -not $ClientId -or -not $secretText) {
        throw "Missing required connection settings. TenantId, ClientId, and ClientSecret are required."
    }

    return [pscustomobject]@{
        TenantId    = $TenantId
        ClientId    = $ClientId
        ClientSecret = $secretText
        OutputPath  = $OutputPath
    }
}

function Get-PbiAccessToken {
    param(
        [Parameter(Mandatory = $true)]
        [string]$TenantId,

        [Parameter(Mandatory = $true)]
        [string]$ClientId,

        [Parameter(Mandatory = $true)]
        [string]$ClientSecret
    )

    $tokenUri = "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token"
    $body = @{
        client_id     = $ClientId
        client_secret = $ClientSecret
        scope         = "https://analysis.windows.net/powerbi/api/.default"
        grant_type    = "client_credentials"
    }

    $tokenResponse = Invoke-RestMethod -Method Post -Uri $tokenUri -Body $body -ContentType "application/x-www-form-urlencoded"
    if (-not $tokenResponse.access_token) {
        throw "Failed to obtain access token from Microsoft Entra ID."
    }

    return $tokenResponse.access_token
}

function Invoke-PbiApiWithRetry {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Uri,

        [Parameter(Mandatory = $true)]
        [hashtable]$Headers,

        [Parameter(Mandatory = $false)]
        [int]$MaxRetries = 5,

        [Parameter(Mandatory = $false)]
        [int]$InitialBackoffSeconds = 2
    )

    $retryCount = 0
    $backoffSeconds = $InitialBackoffSeconds
    $startTime = [DateTime]::UtcNow
    $endpoint = (([uri]$Uri).AbsolutePath -split '/')[-1]

    [void]($script:ApiMetrics.TotalRequests++)
    if (-not $script:ApiMetrics.RequestsByEndpoint.ContainsKey($endpoint)) {
        $script:ApiMetrics.RequestsByEndpoint[$endpoint] = 0
    }
    [void]($script:ApiMetrics.RequestsByEndpoint[$endpoint]++)

    while ($retryCount -le $MaxRetries) {
        try {
            $response = Invoke-RestMethod -Method Get -Uri $Uri -Headers $Headers -TimeoutSec 60
            [void]($script:ApiMetrics.SuccessfulRequests++)
            return $response
        }
        catch {
            $statusCode = $null
            $retryAfter = $null

            if ($_.Exception.Response) {
                try {
                    $statusCode = [int]$_.Exception.Response.StatusCode.value__
                }
                catch { }
                
                try {
                    $retryAfterHeader = $_.Exception.Response.Headers['Retry-After']
                    if ($retryAfterHeader) {
                        [void][int]::TryParse([string]$retryAfterHeader, [ref]$retryAfter)
                    }
                }
                catch { }
            }

            $isThrottle = ($statusCode -eq 429)
            $isRetryable = $isThrottle -or ($statusCode -ge 500 -and $statusCode -lt 600) -or ($statusCode -eq 408)

            if ($isThrottle) {
                [void]($script:ApiMetrics.ThrottledRequests++)
                $script:ApiMetrics.ThrottleEventsByTime += [pscustomobject]@{
                    Timestamp  = [DateTime]::UtcNow.ToString('o')
                    Uri        = $Uri
                    RetryAfter = $retryAfter
                }
            }

            if ($isRetryable -and $retryCount -lt $MaxRetries) {
                $waitSeconds = if ($retryAfter) { $retryAfter } else { $backoffSeconds }
                [void]($script:ApiMetrics.RetryAttempts++)
                [void]($script:ApiMetrics.TotalWaitSeconds += $waitSeconds)

                $logMsg = "API throttle/error (HTTP $statusCode). Attempt $($retryCount + 1)/$MaxRetries. Waiting $waitSeconds second(s). URI: $Uri"
                Write-LogMessage -Level 'WARNING' -Message $logMsg
                Start-Sleep -Seconds $waitSeconds

                $backoffSeconds = [math]::Min(60, $backoffSeconds * 2)
                [void]($retryCount++)
                continue
            }

            [void]($script:ApiMetrics.FailedRequests++)
            $errorMsg = "API request failed (HTTP $statusCode): $($_.Exception.Message)"
            Write-LogMessage -Level 'ERROR' -Message $errorMsg
            throw
        }
    }

    throw "Max retries ($MaxRetries) exceeded for URI: $Uri"
}

function Invoke-PbiApiPaged {
    param(
        [Parameter(Mandatory = $true)]
        [string]$InitialUri,

        [Parameter(Mandatory = $true)]
        [hashtable]$Headers,

        [Parameter(Mandatory = $false)]
        [string]$ResourceType = "items"
    )

    $results = New-Object System.Collections.Generic.List[object]
    $nextUri = $InitialUri
    $pageCount = 0

    while ($nextUri) {
        $pageCount++
        $response = Invoke-PbiApiWithRetry -Uri $nextUri -Headers $Headers

        if ($response.value) {
            foreach ($item in $response.value) {
                [void]$results.Add($item)
            }
            $pageSize = @($response.value).Count
        }
        else {
            $pageSize = 0
        }

        Write-LogMessage -Level 'INFO' -Message "Fetched page $pageCount ($pageSize $ResourceType). Total so far: $($results.Count)"

        $odataNextLink = $null
        $legacyNextLink = $null
        $continuationUri = $null

        if ($response.PSObject.Properties['@odata.nextLink']) {
            $odataNextLink = [string]$response.PSObject.Properties['@odata.nextLink'].Value
        }
        if ($response.PSObject.Properties['odataNextLink']) {
            $legacyNextLink = [string]$response.PSObject.Properties['odataNextLink'].Value
        }
        if ($response.PSObject.Properties['continuationUri']) {
            $continuationUri = [string]$response.PSObject.Properties['continuationUri'].Value
        }

        if (-not [string]::IsNullOrWhiteSpace($odataNextLink)) {
            $nextUri = $odataNextLink
        }
        elseif (-not [string]::IsNullOrWhiteSpace($legacyNextLink)) {
            $nextUri = $legacyNextLink
        }
        elseif (-not [string]::IsNullOrWhiteSpace($continuationUri)) {
            $nextUri = $continuationUri
        }
        else {
            $nextUri = $null
        }
    }

    Write-LogMessage -Level 'INFO' -Message "Pagination complete: fetched $($results.Count) total $ResourceType in $pageCount pages"
    return $results
}

function Invoke-PbiApi {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Uri,

        [Parameter(Mandatory = $true)]
        [hashtable]$Headers
    )

    return Invoke-PbiApiWithRetry -Uri $Uri -Headers $Headers
}

function Join-Unique {
    param(
        [Parameter(Mandatory = $false)]
        [AllowNull()]
        [array]$Items,

        [Parameter(Mandatory = $false)]
        [string]$Delimiter = ";"
    )

    if (-not $Items) {
        return ""
    }

    $clean = $Items |
        Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } |
        Select-Object -Unique

    if (-not $clean) {
        return ""
    }

    return ($clean -join $Delimiter)
}

function Get-ObjectPropertyValue {
    param(
        [Parameter(Mandatory = $true)]
        [object]$InputObject,

        [Parameter(Mandatory = $true)]
        [string]$PropertyName,

        [Parameter(Mandatory = $false)]
        [string]$DefaultValue = ""
    )

    if ($null -eq $InputObject) {
        return $DefaultValue
    }

    $prop = $InputObject.PSObject.Properties[$PropertyName]
    if ($null -eq $prop -or $null -eq $prop.Value) {
        return $DefaultValue
    }

    return [string]$prop.Value
}

function Get-DatasetDetails {
    param(
        [Parameter(Mandatory = $true)]
        [string]$DatasetId,

        [Parameter(Mandatory = $true)]
        [hashtable]$Headers
    )

    $base = "https://api.powerbi.com/v1.0/myorg/admin/datasets/$DatasetId"

    $datasources = @()
    $tables = @()

    try {
        Write-LogMessage -Level 'DEBUG' -Message "Fetching datasources for dataset: $DatasetId"
        $dsSourceResp = Invoke-PbiApi -Uri "$base/datasources" -Headers $Headers
        if ($dsSourceResp.value) {
            $datasources = $dsSourceResp.value
            Write-LogMessage -Level 'DEBUG' -Message "Found $($datasources.Count) datasources for dataset: $DatasetId"
        }
    }
    catch {
        Write-LogMessage -Level 'WARNING' -Message "Could not retrieve datasources for dataset $DatasetId. $($_.Exception.Message)"
    }

    try {
        Write-LogMessage -Level 'DEBUG' -Message "Fetching tables for dataset: $DatasetId"
        $tablesResp = Invoke-PbiApi -Uri "$base/tables" -Headers $Headers
        if ($tablesResp.value) {
            $tables = $tablesResp.value
            Write-LogMessage -Level 'DEBUG' -Message "Found $($tables.Count) tables for dataset: $DatasetId"
        }
    }
    catch {
        Write-LogMessage -Level 'WARNING' -Message "Could not retrieve tables for dataset $DatasetId. $($_.Exception.Message)"
    }

    $dataSourceTypes = @()
    $serverNames = @()
    $databaseNames = @()
    $connectionDetails = @()

    foreach ($src in $datasources) {
        $datasourceType = Get-ObjectPropertyValue -InputObject $src -PropertyName "datasourceType"
        if (-not [string]::IsNullOrWhiteSpace($datasourceType)) {
            $dataSourceTypes += $datasourceType
        }

        $connectionDetailsValue = $null
        if ($src.PSObject.Properties['connectionDetails']) {
            $connectionDetailsValue = $src.PSObject.Properties['connectionDetails'].Value
        }

        if ($null -ne $connectionDetailsValue) {
            $cdObj = $connectionDetailsValue
            if ($cdObj -is [string]) {
                $connectionDetails += $cdObj
                try {
                    $parsed = $cdObj | ConvertFrom-Json
                    $parsedServer = Get-ObjectPropertyValue -InputObject $parsed -PropertyName "server"
                    $parsedDatabase = Get-ObjectPropertyValue -InputObject $parsed -PropertyName "database"
                    if (-not [string]::IsNullOrWhiteSpace($parsedServer)) { $serverNames += $parsedServer }
                    if (-not [string]::IsNullOrWhiteSpace($parsedDatabase)) { $databaseNames += $parsedDatabase }
                }
                catch {
                    # Non-JSON connectionDetails; keep raw string only.
                }
            }
            else {
                $connectionDetails += ($cdObj | ConvertTo-Json -Compress)
                $objServer = Get-ObjectPropertyValue -InputObject $cdObj -PropertyName "server"
                $objDatabase = Get-ObjectPropertyValue -InputObject $cdObj -PropertyName "database"
                if (-not [string]::IsNullOrWhiteSpace($objServer)) { $serverNames += $objServer }
                if (-not [string]::IsNullOrWhiteSpace($objDatabase)) { $databaseNames += $objDatabase }
            }
        }
    }

    $tableNames = @()
    foreach ($tbl in $tables) {
        $tableName = Get-ObjectPropertyValue -InputObject $tbl -PropertyName "name"
        if (-not [string]::IsNullOrWhiteSpace($tableName)) {
            $tableNames += $tableName
        }
    }

    return [pscustomobject]@{
        DataSourceTypes   = Join-Unique -Items $dataSourceTypes
        DataSourceServers = Join-Unique -Items $serverNames
        Databases         = Join-Unique -Items $databaseNames
        ConnectionDetails = Join-Unique -Items $connectionDetails
        Tables            = Join-Unique -Items $tableNames
    }
}

function Get-WorkspaceNameIndex {
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$Headers
    )

    $groupsUri = "https://api.powerbi.com/v1.0/myorg/admin/groups?`$top=5000"
    Write-LogMessage -Level 'INFO' -Message "Retrieving tenant workspaces..."
    $workspaces = Invoke-PbiApiPaged -InitialUri $groupsUri -Headers $Headers -ResourceType "workspaces"

    $workspaceById = @{}
    foreach ($workspace in $workspaces) {
        $workspaceId = Get-ObjectPropertyValue -InputObject $workspace -PropertyName "id"
        if ([string]::IsNullOrWhiteSpace($workspaceId)) {
            continue
        }

        $workspaceName = Get-ObjectPropertyValue -InputObject $workspace -PropertyName "name"
        $workspaceById[$workspaceId] = $workspaceName
    }

    Write-LogMessage -Level 'INFO' -Message "Workspace index built with $($workspaceById.Count) entries."
    return $workspaceById
}

function Get-ReportLineageExport {
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$Headers
    )

    $reportsUri = "https://api.powerbi.com/v1.0/myorg/admin/reports?`$top=5000"
    $datasetsUri = "https://api.powerbi.com/v1.0/myorg/admin/datasets?`$top=5000"

    Write-LogMessage -Level 'INFO' -Message "Retrieving tenant reports..."
    $reports = Invoke-PbiApiPaged -InitialUri $reportsUri -Headers $Headers -ResourceType "reports"

    Write-LogMessage -Level 'INFO' -Message "Retrieving tenant datasets..."
    $datasets = Invoke-PbiApiPaged -InitialUri $datasetsUri -Headers $Headers -ResourceType "datasets"

    $workspaceById = Get-WorkspaceNameIndex -Headers $Headers

    Write-LogMessage -Level 'INFO' -Message "Building dataset index from $($datasets.Count) datasets..."
    $datasetById = @{}
    foreach ($ds in $datasets) {
        if ($ds.id) {
            $datasetById[[string]$ds.id] = $ds
        }
    }

    $datasetDetailCache = @{}
    $outputRows = New-Object System.Collections.Generic.List[object]

    Write-LogMessage -Level 'INFO' -Message "Processing $($reports.Count) reports..."
    $reportIndex = 0

    foreach ($report in $reports) {
        $reportIndex++
        $percentComplete = [math]::Round(($reportIndex / $reports.Count) * 100, 0)
        Write-Progress -Activity "Processing Reports" -Status "Report $reportIndex of $($reports.Count)" -PercentComplete $percentComplete

        $datasetId = [string]$report.datasetId
        if (-not $datasetId) {
            $datasetId = ""
        }

        $workspaceId = Get-ObjectPropertyValue -InputObject $report -PropertyName "workspaceId"
        $workspaceName = ""
        if (-not [string]::IsNullOrWhiteSpace($workspaceId) -and $workspaceById.ContainsKey($workspaceId)) {
            $workspaceName = [string]$workspaceById[$workspaceId]
        }

        $dataset = $null
        if ($datasetId -and $datasetById.ContainsKey($datasetId)) {
            $dataset = $datasetById[$datasetId]
        }

        $detail = $null
        if ($datasetId) {
            if ($datasetDetailCache.ContainsKey($datasetId)) {
                $detail = $datasetDetailCache[$datasetId]
            }
            else {
                Write-LogMessage -Level 'DEBUG' -Message "Fetching details for dataset $datasetId (report: $($report.name))"
                $detail = Get-DatasetDetails -DatasetId $datasetId -Headers $Headers
                $datasetDetailCache[$datasetId] = $detail
            }
        }
        else {
            $detail = [pscustomobject]@{
                DataSourceTypes   = ""
                DataSourceServers = ""
                Databases         = ""
                ConnectionDetails = ""
                Tables            = ""
            }
        }

        $row = [pscustomobject]@{
            ReportId            = Get-ObjectPropertyValue -InputObject $report -PropertyName "id"
            ReportName          = Get-ObjectPropertyValue -InputObject $report -PropertyName "name"
            WorkspaceId         = $workspaceId
            WorkspaceName       = $workspaceName
            WebUrl              = Get-ObjectPropertyValue -InputObject $report -PropertyName "webUrl"
            EmbedUrl            = Get-ObjectPropertyValue -InputObject $report -PropertyName "embedUrl"
            IsOwnedByMe         = Get-ObjectPropertyValue -InputObject $report -PropertyName "isOwnedByMe"
            DatasetId           = $datasetId
            DatasetName         = Get-ObjectPropertyValue -InputObject $dataset -PropertyName "name"
            IsRefreshable       = Get-ObjectPropertyValue -InputObject $dataset -PropertyName "isRefreshable"
            ConfiguredBy        = Get-ObjectPropertyValue -InputObject $dataset -PropertyName "configuredBy"
            DataSourceTypes     = $detail.DataSourceTypes
            DataSourceServers   = $detail.DataSourceServers
            Databases           = $detail.Databases
            Tables              = $detail.Tables
            RawConnectionDetail = $detail.ConnectionDetails
            ExtractedAtUtc      = (Get-Date).ToUniversalTime().ToString("o")
        }

        [void]$outputRows.Add($row)
    }

    Write-Progress -Activity "Processing Reports" -Completed

    Write-LogMessage -Level 'INFO' -Message "Report processing complete. Processed $($outputRows.Count) reports with $($datasetDetailCache.Count) unique datasets."
    return $outputRows
}

try {
    # Initialize logging
    $logDir = Split-Path -Path $LogPath -Parent
    if ($logDir -and -not (Test-Path -Path $logDir -PathType Container)) {
        New-Item -Path $logDir -ItemType Directory -Force | Out-Null
    }
    Add-Content -Path $LogPath -Value "=== Power BI Report Lineage Export Started at $(Get-Date -Format 'o') ===" -Encoding UTF8

    Write-LogMessage -Level 'INFO' -Message "Log file: $LogPath"
    Write-LogMessage -Level 'INFO' -Message "Output CSV: $OutputPath"
    Write-LogMessage -Level 'INFO' -Message "Metrics file: $MetricsPath"

    $settings = Resolve-ConnectionSettings `
        -ConfigPath $ConfigPath `
        -TenantId $TenantId `
        -ClientId $ClientId `
        -ClientSecret $ClientSecret `
        -OutputPath $OutputPath

    Write-LogMessage -Level 'INFO' -Message "Authenticating with service principal..."
    $token = Get-PbiAccessToken -TenantId $settings.TenantId -ClientId $settings.ClientId -ClientSecret $settings.ClientSecret

    $headers = @{
        Authorization = "Bearer $token"
    }

    Write-LogMessage -Level 'INFO' -Message "Starting report lineage extraction..."
    $results = Get-ReportLineageExport -Headers $headers

    $outDir = Split-Path -Path $settings.OutputPath -Parent
    if ($outDir -and -not (Test-Path -Path $outDir -PathType Container)) {
        New-Item -Path $outDir -ItemType Directory -Force | Out-Null
    }

    Write-LogMessage -Level 'INFO' -Message "Exporting CSV with $($results.Count) rows..."
    $results |
        Sort-Object -Property WorkspaceId, ReportName |
        Export-Csv -Path $settings.OutputPath -NoTypeInformation -Encoding UTF8

    # Export metrics
    $script:ApiMetrics.EndTime = [DateTime]::UtcNow
    $elapsedSeconds = ($script:ApiMetrics.EndTime - $script:ApiMetrics.StartTime).TotalSeconds
    
    $metricsObject = [ordered]@{
        ExecutionSummary = [ordered]@{
            StartTime           = $script:ApiMetrics.StartTime.ToString('o')
            EndTime             = $script:ApiMetrics.EndTime.ToString('o')
            DurationSeconds     = $elapsedSeconds
            ReportsExported     = $results.Count
        }
        ApiMetrics = [ordered]@{
            TotalRequests       = $script:ApiMetrics.TotalRequests
            SuccessfulRequests  = $script:ApiMetrics.SuccessfulRequests
            FailedRequests      = $script:ApiMetrics.FailedRequests
            ThrottledRequests   = $script:ApiMetrics.ThrottledRequests
            RetryAttempts       = $script:ApiMetrics.RetryAttempts
            TotalWaitSeconds    = $script:ApiMetrics.TotalWaitSeconds
        }
        RequestsByEndpoint = $script:ApiMetrics.RequestsByEndpoint
        ThrottleEvents = $script:ApiMetrics.ThrottleEventsByTime
    }

    $metricsJson = $metricsObject | ConvertTo-Json -Depth 10
    Set-Content -Path $MetricsPath -Value $metricsJson -Encoding UTF8

    Write-LogMessage -Level 'INFO' -Message "CSV exported: $($settings.OutputPath)"
    Write-LogMessage -Level 'INFO' -Message "Metrics exported: $MetricsPath"
    Write-LogMessage -Level 'INFO' -Message "Total reports: $($results.Count)"
    Write-LogMessage -Level 'INFO' -Message "Total API requests: $($script:ApiMetrics.TotalRequests) (success: $($script:ApiMetrics.SuccessfulRequests), throttle: $($script:ApiMetrics.ThrottledRequests), failed: $($script:ApiMetrics.FailedRequests))"
    Write-LogMessage -Level 'INFO' -Message "Total retry attempts: $($script:ApiMetrics.RetryAttempts) with total wait time: $($script:ApiMetrics.TotalWaitSeconds) seconds"
    Write-LogMessage -Level 'INFO' -Message "Execution completed in $([math]::Round($elapsedSeconds, 2)) seconds"

    Write-Host ""
    Write-Host "=== EXECUTION SUMMARY ===" -ForegroundColor Cyan
    Write-Host "Reports exported:     $($results.Count)" -ForegroundColor Green
    Write-Host "CSV output:           $($settings.OutputPath)" -ForegroundColor Green
    Write-Host "Metrics output:       $MetricsPath" -ForegroundColor Green
    Write-Host "Log file:             $LogPath" -ForegroundColor Green
    Write-Host "Duration:             $([math]::Round($elapsedSeconds, 2)) seconds" -ForegroundColor Green
    Write-Host "API Requests:         $($script:ApiMetrics.TotalRequests) total (throttled: $($script:ApiMetrics.ThrottledRequests))" -ForegroundColor Green
    Write-Host "Retry wait time:      $($script:ApiMetrics.TotalWaitSeconds) seconds" -ForegroundColor Green
    Write-Host ""
}
catch {
    $errorMsg = "Execution failed: $($_.Exception.Message)"
    Write-LogMessage -Level 'ERROR' -Message $errorMsg
    Write-Host $errorMsg -ForegroundColor Red
    exit 1
}

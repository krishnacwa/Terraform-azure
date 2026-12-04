# =====================================================================
# Azure Log Coverage Audit  ->  Excel report (summary + pivots + detail)
# Requires: PowerShell 7+, Az.Accounts, Az.ResourceGraph, ImportExcel
# Needs Reader access on all subscriptions.
# =====================================================================

foreach ($m in 'Az.Accounts','Az.ResourceGraph','ImportExcel') {
    if (-not (Get-Module -ListAvailable -Name $m)) { Install-Module $m -Scope CurrentUser -Force }
}
Import-Module Az.Accounts, Az.ResourceGraph, ImportExcel

if (-not (Get-AzContext)) { Connect-AzAccount -UseDeviceAuthentication }

$reportPath = ".\Azure-Log-Coverage-Report-$(Get-Date -Format 'yyyyMMdd-HHmm').xlsx"

# ---------------------------------------------------------------------
# 1. Pull all resources + subscription NAME (single Resource Graph query)
# ---------------------------------------------------------------------
$query = @"
resources
| where type !in~ ('microsoft.resources/subscriptions/resourcegroups')
| join kind=leftouter (
    resourcecontainers
    | where type == 'microsoft.resources/subscriptions'
    | project subscriptionId, subscriptionName = name
  ) on subscriptionId
| project subscriptionId, subscriptionName, resourceGroup, location, name, type, kind, id,
          status = coalesce(tostring(properties.extended.instanceView.powerState.displayStatus),
                            tostring(properties.provisioningState), 'N/A')
"@

$all = @(); $skip = $null
do {
    $p = @{ Query = $query; First = 1000; UseTenantScope = $true }
    if ($skip) { $p.SkipToken = $skip }
    $r = Search-AzGraph @p
    if ($r.Data) { $all += $r.Data; $skip = $r.SkipToken } else { $all += $r; $skip = $null }
} while ($skip)
"Total resources found: $($all.Count)"

# ---------------------------------------------------------------------
# 2. Check diagnostic settings in parallel (same logic as before)
# ---------------------------------------------------------------------
$batchSize = 500
$raw = @()
$startTime = Get-Date
for ($start = 0; $start -lt $all.Count; $start += $batchSize) {
    # Refresh the token each batch so long runs never expire
    $token = (Get-AzAccessToken -ResourceUrl "https://management.azure.com").Token
    if ($token -is [securestring]) { $token = $token | ConvertFrom-SecureString -AsPlainText }
    $end = [math]::Min($start + $batchSize, $all.Count) - 1

    $raw += $all[$start..$end] | ForEach-Object -ThrottleLimit 20 -Parallel {
    $res = $_
    $uri = "https://management.azure.com$($res.id)/providers/microsoft.insights/diagnosticSettings?api-version=2021-05-01-preview"
    $headers = @{ Authorization = "Bearer $using:token" }
    $logsStatus = "NotEnabled"

    for ($i = 0; $i -lt 4; $i++) {
        try {
            $resp = Invoke-RestMethod -Uri $uri -Headers $headers -Method Get -ErrorAction Stop
            $enabled = $resp.value | Where-Object {
                $_.properties.workspaceId -and
                ($_.properties.logs | Where-Object enabled -eq $true)
            }
            $logsStatus = if ($enabled) { "Enabled" } else { "NotEnabled" }
            break
        } catch {
            $code = $_.Exception.Response.StatusCode.value__
            if ($code -eq 429) { Start-Sleep -Seconds (5 * ($i + 1)); continue }
            if ($code -in 400, 404) { $logsStatus = "NotSupported"; break }
            $logsStatus = "CheckFailed($code)"; break
        }
    }

    [pscustomobject]@{
        SubscriptionName = $res.subscriptionName
        SubscriptionId   = $res.subscriptionId
        ResourceGroup    = $res.resourceGroup
        Region           = $res.location
        ResourceName     = $res.name
        ResourceType     = $res.type
        Kind             = $res.kind
        ResourceId       = $res.id
        CurrentStatus    = $res.status
        LogsStatus       = $logsStatus
    }
    }

    $done = [math]::Min($end + 1, $all.Count)
    $mins = [math]::Round(((Get-Date) - $startTime).TotalMinutes, 1)
    Write-Host "Checked $done of $($all.Count) resources  ($mins min elapsed)" -ForegroundColor Cyan
}

# ---------------------------------------------------------------------
# 3. Friendly service names (for management-readable grouping)
# ---------------------------------------------------------------------
$friendly = @{
    'microsoft.compute/virtualmachines'                 = 'Virtual Machine'
    'microsoft.compute/virtualmachinescalesets'         = 'VM Scale Set'
    'microsoft.compute/disks'                           = 'Managed Disk'
    'microsoft.storage/storageaccounts'                 = 'Storage Account'
    'microsoft.web/serverfarms'                         = 'App Service Plan'
    'microsoft.sql/servers'                             = 'SQL Server'
    'microsoft.sql/servers/databases'                   = 'SQL Database'
    'microsoft.dbformysql/flexibleservers'              = 'MySQL Flexible Server'
    'microsoft.dbforpostgresql/flexibleservers'         = 'PostgreSQL Flexible Server'
    'microsoft.documentdb/databaseaccounts'             = 'Cosmos DB'
    'microsoft.keyvault/vaults'                         = 'Key Vault'
    'microsoft.network/networksecuritygroups'           = 'Network Security Group'
    'microsoft.network/virtualnetworks'                 = 'Virtual Network'
    'microsoft.network/applicationgateways'             = 'Application Gateway'
    'microsoft.network/loadbalancers'                   = 'Load Balancer'
    'microsoft.network/azurefirewalls'                  = 'Azure Firewall'
    'microsoft.network/publicipaddresses'               = 'Public IP'
    'microsoft.network/networkinterfaces'               = 'Network Interface'
    'microsoft.network/frontdoors'                      = 'Front Door'
    'microsoft.cdn/profiles'                            = 'CDN / Front Door Profile'
    'microsoft.containerservice/managedclusters'        = 'AKS Cluster'
    'microsoft.containerregistry/registries'            = 'Container Registry'
    'microsoft.eventhub/namespaces'                     = 'Event Hub Namespace'
    'microsoft.servicebus/namespaces'                   = 'Service Bus Namespace'
    'microsoft.apimanagement/service'                   = 'API Management'
    'microsoft.logic/workflows'                         = 'Logic App (Consumption)'
    'microsoft.datafactory/factories'                   = 'Data Factory'
    'microsoft.cognitiveservices/accounts'              = 'Cognitive / AI Service'
    'microsoft.search/searchservices'                    = 'AI Search'
    'microsoft.recoveryservices/vaults'                 = 'Recovery Services Vault'
    'microsoft.insights/components'                     = 'Application Insights'
    'microsoft.operationalinsights/workspaces'          = 'Log Analytics Workspace'
    'microsoft.automation/automationaccounts'           = 'Automation Account'
    'microsoft.cache/redis'                             = 'Redis Cache'
    'microsoft.signalrservice/signalr'                  = 'SignalR'
    'microsoft.databricks/workspaces'                   = 'Databricks'
    'microsoft.synapse/workspaces'                      = 'Synapse Workspace'
}

function Get-ServiceName($row) {
    $t = $row.ResourceType.ToLower()
    if ($t -eq 'microsoft.web/sites') {
        if ($row.Kind -match 'functionapp') { return 'Function App' }
        if ($row.Kind -match 'workflowapp') { return 'Logic App (Standard)' }
        return 'Web App / App Service'
    }
    if ($friendly.ContainsKey($t)) { return $friendly[$t] }
    return $t   # fallback: raw resource type for anything not mapped
}

$results = $raw | ForEach-Object {
    [pscustomobject]@{
        SubscriptionName = $_.SubscriptionName
        SubscriptionId   = $_.SubscriptionId
        ResourceGroup    = $_.ResourceGroup
        Region           = $_.Region
        ServiceName      = (Get-ServiceName $_)
        ResourceName     = $_.ResourceName
        ResourceType     = $_.ResourceType
        ResourceId       = $_.ResourceId
        CurrentStatus    = $_.CurrentStatus
        LogsStatus       = $_.LogsStatus
    }
}

# ---------------------------------------------------------------------
# 4. Build summary tables
# ---------------------------------------------------------------------
function New-SummaryRow($name, $group) {
    $enabled   = @($group | Where-Object LogsStatus -eq 'Enabled').Count
    $notEn     = @($group | Where-Object LogsStatus -eq 'NotEnabled').Count
    $notSupp   = @($group | Where-Object LogsStatus -eq 'NotSupported').Count
    $failed    = @($group | Where-Object LogsStatus -like 'CheckFailed*').Count
    $supported = $enabled + $notEn
    [pscustomobject]@{
        Name                    = $name
        'Total Resources'       = @($group).Count
        'Log-Capable Resources' = $supported
        'Logs Enabled'          = $enabled
        'Logs NOT Enabled'      = $notEn
        '% Logs NOT Enabled'    = if ($supported) { [math]::Round($notEn / $supported, 4) } else { 0 }
        'Logging Not Supported' = $notSupp
        'Check Failed'          = $failed
    }
}

$byService = $results | Group-Object ServiceName | ForEach-Object { New-SummaryRow $_.Name $_.Group } |
    Sort-Object 'Logs NOT Enabled' -Descending
$byServiceOut = $byService | Select-Object @{n='Azure Service';e={$_.Name}},
    'Total Resources','Log-Capable Resources','Logs Enabled','Logs NOT Enabled',
    '% Logs NOT Enabled','Logging Not Supported','Check Failed'

$bySub = $results | Group-Object SubscriptionId | ForEach-Object {
    $row = New-SummaryRow $_.Group[0].SubscriptionName $_.Group
    $row | Add-Member -NotePropertyName 'SubscriptionId' -NotePropertyValue $_.Name -PassThru
} | Sort-Object 'Logs NOT Enabled' -Descending
$bySubOut = $bySub | Select-Object @{n='Subscription Name';e={$_.Name}}, SubscriptionId,
    'Total Resources','Log-Capable Resources','Logs Enabled','Logs NOT Enabled',
    '% Logs NOT Enabled','Logging Not Supported','Check Failed'

$total     = New-SummaryRow 'ALL' $results
$notEnabled = @($results | Where-Object LogsStatus -eq 'NotEnabled')

$exec = @(
    [pscustomobject]@{ Metric = 'Report generated';                         Value = (Get-Date -Format 'yyyy-MM-dd HH:mm') }
    [pscustomobject]@{ Metric = 'Subscriptions scanned';                    Value = @($results | Select-Object -Unique SubscriptionId).Count }
    [pscustomobject]@{ Metric = 'Total Azure resources';                    Value = $total.'Total Resources' }
    [pscustomobject]@{ Metric = 'Resources that support logging';           Value = $total.'Log-Capable Resources' }
    [pscustomobject]@{ Metric = 'Logs ENABLED (to Log Analytics)';          Value = $total.'Logs Enabled' }
    [pscustomobject]@{ Metric = 'Logs NOT ENABLED (RCA gap)';               Value = $total.'Logs NOT Enabled' }
    [pscustomobject]@{ Metric = '% of loggable resources WITHOUT logs';     Value = ('{0:P1}' -f $total.'% Logs NOT Enabled') }
    [pscustomobject]@{ Metric = 'Resources that do not support diag. logs'; Value = $total.'Logging Not Supported' }
    [pscustomobject]@{ Metric = 'Checks that failed (re-run / permissions)';Value = $total.'Check Failed' }
    [pscustomobject]@{ Metric = 'Top service with missing logs';            Value = "$($byService[0].Name) ($($byService[0].'Logs NOT Enabled'))" }
    [pscustomobject]@{ Metric = 'Top subscription with missing logs';       Value = "$($bySub[0].Name) ($($bySub[0].'Logs NOT Enabled'))" }
    [pscustomobject]@{ Metric = 'Definition';                               Value = '"Enabled" = a diagnostic setting sending at least one enabled log category to a Log Analytics workspace.' }
)

# ---------------------------------------------------------------------
# 5. Write the Excel workbook
# ---------------------------------------------------------------------
if (Test-Path $reportPath) { Remove-Item $reportPath -Force }

# 5a. Detail: all resources + a real Pivot (Service x Log status)
$pivotAll = [ordered]@{
    'Pivot - Service x Status' = @{
        SourceWorksheet = 'All Resources'
        PivotRows       = @('ServiceName')
        PivotColumns    = @('LogsStatus')
        PivotData       = @{ 'ResourceId' = 'Count' }
        PivotTotals     = 'Both'
        PivotTableName  = 'ServiceByStatus'
    }
}
$results | Export-Excel -Path $reportPath -WorksheetName 'All Resources' -TableName 'AllResources' `
    -TableStyle Medium2 -AutoSize -FreezeTopRow -PivotTableDefinition $pivotAll

# 5b. Detail: NOT enabled only + a real Pivot (Subscription x Service)
$pivotNot = [ordered]@{
    'Pivot - Sub x Service (NotEnabled)' = @{
        SourceWorksheet = 'Logs NOT Enabled'
        PivotRows       = @('SubscriptionName')
        PivotColumns    = @('ServiceName')
        PivotData       = @{ 'ResourceId' = 'Count' }
        PivotTotals     = 'Both'
        PivotTableName  = 'SubByService'
    }
}
$notEnabled | Export-Excel -Path $reportPath -WorksheetName 'Logs NOT Enabled' -TableName 'NotEnabled' `
    -TableStyle Medium3 -AutoSize -FreezeTopRow -PivotTableDefinition $pivotNot

# 5c. Summary sheets (moved to front, so final order is: Executive Summary, By Service, By Subscription, ...)
$bySubOut | Export-Excel -Path $reportPath -WorksheetName 'By Subscription' -TableName 'BySubscription' `
    -TableStyle Medium6 -AutoSize -FreezeTopRow -MoveToStart `
    -ConditionalText (New-ConditionalText -Range 'G:G' -ConditionalType GreaterThan 0.5 -BackgroundColor LightPink)
$byServiceOut | Export-Excel -Path $reportPath -WorksheetName 'By Service' -TableName 'ByService' `
    -TableStyle Medium6 -AutoSize -FreezeTopRow -MoveToStart `
    -ConditionalText (New-ConditionalText -Range 'F:F' -ConditionalType GreaterThan 0.5 -BackgroundColor LightPink)
$exec | Export-Excel -Path $reportPath -WorksheetName 'Executive Summary' -AutoSize -MoveToStart `
    -Title 'Azure Diagnostic Log Coverage - Executive Summary' -TitleBold -TitleSize 14

# Format the % columns on the two summary sheets
$pkg = Open-ExcelPackage -Path $reportPath
Set-ExcelRange -Worksheet $pkg.Workbook.Worksheets['By Service']      -Range 'F:F' -NumberFormat '0.0%'
Set-ExcelRange -Worksheet $pkg.Workbook.Worksheets['By Subscription'] -Range 'G:G' -NumberFormat '0.0%'
Close-ExcelPackage $pkg

# Console recap + also drop the CSV of the NotEnabled list
$notEnabled | Export-Csv .\logs-NOT-enabled.csv -NoTypeInformation
"`n--- Summary ---"
$results | Group-Object LogsStatus | Select-Object Name, Count | Format-Table
"Total resources WITHOUT logs enabled: $($notEnabled.Count)"
"Report saved to: $((Resolve-Path $reportPath).Path)"

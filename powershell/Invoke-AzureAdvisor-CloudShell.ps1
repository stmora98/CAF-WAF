<#
  Azure Advisor Full Export - Paste into Cloud Shell (PowerShell)
  Exports all Advisor recommendations to Excel grouped by pillar.
#>

$_outDir = if ($env:AZWORKSHOP_OUTPUT) { $env:AZWORKSHOP_OUTPUT } else { $HOME }
$outputFile = Join-Path $_outDir "AzureAdvisor_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx"
$availableSubscriptions = @(Get-AzSubscription -ErrorAction Stop)
$subscriptionIds = @($env:AZWORKSHOP_SUBSCRIPTION_IDS -split ',' | Where-Object { $_ })
if ($subscriptionIds.Count -eq 0) {
    $subscriptionIds = @($availableSubscriptions | Where-Object { $_.State -eq 'Enabled' } | Select-Object -ExpandProperty Id)
}
if ($subscriptionIds.Count -eq 0) { throw "No enabled subscriptions are accessible in the current tenant." }

# subscriptionId alone (a GUID) isn't useful in a dashboard filter dropdown - resolve it to
# the friendly display name wherever a row carries one.
$subNameMap = @{}
foreach ($s in $availableSubscriptions) { $subNameMap[$s.Id] = $s.Name }
function Resolve-SubName {
    param([string]$Id)
    if ($Id -and $subNameMap.ContainsKey($Id)) { return $subNameMap[$Id] }
    return $Id
}

if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Install-Module ImportExcel -Scope CurrentUser -Force
}
Import-Module ImportExcel

# ─── Resource Graph retry (handles 429/5xx throttling across large multi-subscription tenants) ──
function Invoke-SearchAzGraphWithRetry {
    param([hashtable]$Parameters, [int]$MaxAttempts = 6)
    $attempt = 0
    do {
        try {
            return Search-AzGraph @Parameters -ErrorAction Stop
        } catch {
            $attempt++
            $statusCode = try { [int]$_.Exception.Response.StatusCode } catch { 0 }
            $transient = ($statusCode -in 429, 408, 500, 502, 503, 504) -or ($_.Exception.Message -match '429|too many requests|throttl|gateway timeout|server error|service unavailable')
            if ($attempt -ge $MaxAttempts -or -not $transient) { throw }
            $delaySeconds = [math]::Min(60, [math]::Pow(2, $attempt))
            Write-Host "  Resource Graph throttled or unavailable. Retrying in $delaySeconds seconds (attempt $attempt/$MaxAttempts)..." -ForegroundColor DarkYellow
            Start-Sleep -Seconds $delaySeconds
        }
    } while ($true)
}

# ─── Azure Management REST retry (handles 429/5xx across up to 250 per-subscription calls) ──
function Invoke-RestMethodWithRetry {
    param([string]$Uri, [string]$Method = 'GET', [hashtable]$Headers, [string]$Body, [int]$TimeoutSec = 60, [int]$MaxAttempts = 5)
    if ($restBatch -and $restBatch.ContainsKey($Uri)) {
        if ($restBatch[$Uri].Error) { throw $restBatch[$Uri].Error }
        return $restBatch[$Uri].Response
    }
    $attempt = 0
    do {
        try {
            if ($Body) {
                return Invoke-RestMethod -Method $Method -Uri $Uri -Headers $Headers -Body $Body -TimeoutSec $TimeoutSec -ErrorAction Stop
            }
            return Invoke-RestMethod -Method $Method -Uri $Uri -Headers $Headers -TimeoutSec $TimeoutSec -ErrorAction Stop
        } catch {
            $attempt++
            $statusCode = try { [int]$_.Exception.Response.StatusCode } catch { 0 }
            if ($attempt -ge $MaxAttempts -or $statusCode -notin @(429, 408, 500, 502, 503, 504)) { throw }
            $retryAfter = try { [int]$_.Exception.Response.Headers['Retry-After'] } catch { 0 }
            $delaySeconds = if ($retryAfter -gt 0) { $retryAfter } else { [math]::Min(30, [math]::Pow(2, $attempt)) }
            Write-Host "  Azure Management API returned HTTP $statusCode. Retrying in $delaySeconds seconds (attempt $attempt/$MaxAttempts)..." -ForegroundColor DarkYellow
            Start-Sleep -Seconds $delaySeconds
        }
    } while ($true)
}

function Run-Query {
    param([string]$Query, [string]$Sheet)
    $all = [System.Collections.Generic.List[object]]::new(); $skip = $null
    if ($graphBatch -and $graphBatch.ContainsKey($Query)) {
        foreach ($row in @(Get-WorkshopCachedRows $graphBatch $Query)) { $all.Add($row) }
    } else {
    do {
        $p = @{ Query = $Query; Subscription = $subscriptionIds; First = 1000 }
        if ($skip) { $p['SkipToken'] = $skip }
        $r = Invoke-SearchAzGraphWithRetry -Parameters $p
        foreach ($row in $r.Data) { $all.Add($row) }
        $skip = $r.SkipToken
    } while ($skip)
    }
    $all = $all.ToArray()
    foreach ($row in $all) {
        if ($row.PSObject.Properties.Match('subscriptionId').Count -gt 0) {
            $row | Add-Member -NotePropertyName Subscription -NotePropertyValue (Resolve-SubName $row.subscriptionId) -Force
        }
    }
    if ($all.Count -eq 0) { $all = @([PSCustomObject]@{ Result = "No recommendations" }) }
    $all | Export-Excel -Path $outputFile -WorksheetName $Sheet -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow -TableStyle Medium6
    Write-Host "  [$Sheet] $($all.Count) rows" -ForegroundColor Gray
}

Write-Host "`n=== Azure Advisor Export ===" -ForegroundColor Cyan
$graphBatch = @{}
$restBatch = @{}
if ($PSScriptRoot -and (Test-Path (Join-Path $PSScriptRoot 'Workshop.Collection.ps1'))) {
    . (Join-Path $PSScriptRoot 'Workshop.Collection.ps1')
    $queries = @(Get-WorkshopLiteralQueries -Path $PSCommandPath -CommandNames @('Run-Query'))
    $graphBatch = Invoke-WorkshopGraphBatch -Queries $queries -SubscriptionIds $subscriptionIds
}

# All recommendations (overview)
Run-Query -Sheet "AllRecommendations" -Query '
advisorresources
| where type == "microsoft.advisor/recommendations"
| extend category = tostring(properties.category),
         impact = tostring(properties.impact),
         impactedType = tostring(properties.impactedField),
         impactedResource = tostring(properties.impactedValue),
         problem = tostring(properties.shortDescription.problem),
         solution = tostring(properties.shortDescription.solution)
| project category, impact, impactedType, impactedResource, problem, solution,
          resourceGroup, subscriptionId
| order by category asc, impact desc'

# Reliability
Run-Query -Sheet "Reliability" -Query '
advisorresources
| where type == "microsoft.advisor/recommendations"
| where properties.category == "HighAvailability"
| extend impact = tostring(properties.impact),
         impactedType = tostring(properties.impactedField),
         impactedResource = tostring(properties.impactedValue),
         problem = tostring(properties.shortDescription.problem),
         solution = tostring(properties.shortDescription.solution)
| project impact, impactedType, impactedResource, problem, solution,
          resourceGroup, subscriptionId
| order by impact desc'

# Security
Run-Query -Sheet "Security" -Query '
advisorresources
| where type == "microsoft.advisor/recommendations"
| where properties.category == "Security"
| extend impact = tostring(properties.impact),
         impactedType = tostring(properties.impactedField),
         impactedResource = tostring(properties.impactedValue),
         problem = tostring(properties.shortDescription.problem),
         solution = tostring(properties.shortDescription.solution)
| project impact, impactedType, impactedResource, problem, solution,
          resourceGroup, subscriptionId
| order by impact desc'

# Cost (with savings estimates)
Run-Query -Sheet "Cost" -Query '
advisorresources
| where type == "microsoft.advisor/recommendations"
| where properties.category == "Cost"
| extend impact = tostring(properties.impact),
         impactedType = tostring(properties.impactedField),
         impactedResource = tostring(properties.impactedValue),
         problem = tostring(properties.shortDescription.problem),
         solution = tostring(properties.shortDescription.solution),
         savingsAmount = tostring(properties.extendedProperties.savingsAmount),
         savingsCurrency = tostring(properties.extendedProperties.savingsCurrency),
         annualSavings = tostring(properties.extendedProperties.annualSavingsAmount),
         currentSku = tostring(properties.extendedProperties.currentSku),
         targetSku = tostring(properties.extendedProperties.targetSku)
| project impact, impactedType, impactedResource, problem, solution,
          currentSku, targetSku, savingsAmount, savingsCurrency, annualSavings,
          resourceGroup, subscriptionId
| order by impact desc'

# Operational Excellence
Run-Query -Sheet "OperationalExcellence" -Query '
advisorresources
| where type == "microsoft.advisor/recommendations"
| where properties.category == "OperationalExcellence"
| extend impact = tostring(properties.impact),
         impactedType = tostring(properties.impactedField),
         impactedResource = tostring(properties.impactedValue),
         problem = tostring(properties.shortDescription.problem),
         solution = tostring(properties.shortDescription.solution)
| project impact, impactedType, impactedResource, problem, solution,
          resourceGroup, subscriptionId
| order by impact desc'

# Performance
Run-Query -Sheet "Performance" -Query '
advisorresources
| where type == "microsoft.advisor/recommendations"
| where properties.category == "Performance"
| extend impact = tostring(properties.impact),
         impactedType = tostring(properties.impactedField),
         impactedResource = tostring(properties.impactedValue),
         problem = tostring(properties.shortDescription.problem),
         solution = tostring(properties.shortDescription.solution)
| project impact, impactedType, impactedResource, problem, solution,
          resourceGroup, subscriptionId
| order by impact desc'

# Summary by category and impact
Run-Query -Sheet "SummaryByCategory" -Query '
advisorresources
| where type == "microsoft.advisor/recommendations"
| extend category = tostring(properties.category),
         impact = tostring(properties.impact)
| summarize Count=count() by category, impact
| order by category asc, impact desc'

# Summary by resource type
Run-Query -Sheet "SummaryByResource" -Query '
advisorresources
| where type == "microsoft.advisor/recommendations"
| extend category = tostring(properties.category),
         impactedType = tostring(properties.impactedField)
| summarize Count=count() by impactedType, category
| order by Count desc'

# Reservation / Savings Plan recommendations (rate optimization) - subscription-scoped
# REST call, not Resource Graph, since these come from Microsoft.Consumption, not ARG.
Write-Host "`nChecking reservation & savings plan recommendations..." -ForegroundColor Cyan
$reservationRows = @()
try {
    $tokenResponse = Get-AzAccessToken -ResourceUrl 'https://management.azure.com/'
    $accessToken = if ($tokenResponse.Token -is [System.Security.SecureString]) {
        [System.Net.NetworkCredential]::new('', $tokenResponse.Token).Password
    } else { [string]$tokenResponse.Token }
    $headers = @{ Authorization = "Bearer $accessToken" }

    $subs = @($availableSubscriptions | Where-Object { $_.Id -in $subscriptionIds })
    if (Get-Command Invoke-WorkshopCollectionBatch -ErrorAction SilentlyContinue) {
        $requests = @($subs | ForEach-Object {
            $uri = "https://management.azure.com/subscriptions/$($_.Id)/providers/Microsoft.Consumption/reservationRecommendations?api-version=2021-10-01"
            [PSCustomObject]@{ Kind = 'Rest'; Key = $uri; Uri = $uri; Method = 'GET'; Headers = $headers }
        })
        $restBatch = Invoke-WorkshopCollectionBatch -Requests $requests -MaxAttempts 5 -MaxDelay 30
    }
    foreach ($sub in $subs) {
        $uri = "https://management.azure.com/subscriptions/$($sub.Id)/providers/Microsoft.Consumption/reservationRecommendations?api-version=2021-10-01"
        try {
            $resp = Invoke-RestMethodWithRetry -Uri $uri -Method GET -Headers $headers -TimeoutSec 60
            foreach ($item in @($resp.value)) {
                $p = $item.properties
                $reservationRows += [PSCustomObject]@{
                    Subscription      = $sub.Name
                    SubscriptionId    = $sub.Id
                    ResourceType      = $p.resourceType
                    SkuName           = $p.skuName
                    Location          = $p.location
                    Term              = $p.term
                    LookBackPeriod    = $p.lookBackPeriod
                    RecommendedQty    = $p.recommendedQuantity
                    CostWithNoRI      = $p.costWithNoReservedInstances
                    CostWithRI        = $p.totalCostWithReservedInstances
                    NetSavings        = $p.netSavings
                    Currency          = $p.currency
                    Scope             = $p.scope
                }
            }
        } catch {
            $status = try { [int]$_.Exception.Response.StatusCode } catch { 0 }
            if ($status -in @(403, 401)) {
                Write-Host "  ! No permission to read reservation recommendations for subscription $($sub.Name) (needs Cost Management Reader)." -ForegroundColor DarkYellow
            } else {
                Write-Host "  ! Reservation recommendations unavailable for subscription $($sub.Name): $($_.Exception.Message)" -ForegroundColor DarkYellow
            }
        }
    }
} catch {
    Write-Host "  ! Could not check reservation recommendations: $($_.Exception.Message)" -ForegroundColor DarkYellow
}

if ($reservationRows.Count -eq 0) {
    $reservationRows = @([PSCustomObject]@{ Result = "No reservation/savings plan recommendations found (or permission unavailable - requires Cost Management Reader)" })
}
$reservationRows | Export-Excel -Path $outputFile -WorksheetName "ReservationRecommendations" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow -TableStyle Medium6
Write-Host "  [ReservationRecommendations] $($reservationRows.Count) rows" -ForegroundColor Gray

Write-Host "`n✅ Advisor export complete!" -ForegroundColor Green
Write-Host "📁 File: $outputFile" -ForegroundColor Cyan
Write-Host "💡 In Cloud Shell, click download icon to get the file.`n" -ForegroundColor Yellow

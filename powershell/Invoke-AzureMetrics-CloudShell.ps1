<#
  Azure Monitor Metrics Discovery - Right-Sizing & Reliability Gaps
  Paste into Cloud Shell (PowerShell). Queries metrics per resource (slower than ARG).
  Covers last 30 days of metric data.
  Monitor reads use four workers by default. AZWORKSHOP_METRICS_THROTTLE overrides
  AZWORKSHOP_COLLECTION_THROTTLE (both must be integers from 1-16). Inventory order,
  warnings and Excel writes remain
  on the caller thread; workers share only the explicitly supplied auth context.
#>

$_outDir = if ($env:AZWORKSHOP_OUTPUT) { $env:AZWORKSHOP_OUTPUT } else { $HOME }
$outputFile = Join-Path $_outDir "AzureMetrics_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx"
$daysBack = 30
$startTime = (Get-Date).AddDays(-$daysBack)
$endTime = Get-Date
$subscriptionIds = @($env:AZWORKSHOP_SUBSCRIPTION_IDS -split ',' | Where-Object { $_ })
if ($subscriptionIds.Count -eq 0) {
    $subscriptionIds = @(Get-AzSubscription -ErrorAction Stop | Where-Object { $_.State -eq 'Enabled' } | Select-Object -ExpandProperty Id)
}
if ($subscriptionIds.Count -eq 0) { throw "No enabled subscriptions are accessible in the current tenant." }

# subscriptionId alone (a GUID) isn't useful in a dashboard filter dropdown - resolve it to
# the friendly display name wherever a row carries one.
$subNameMap = @{}
foreach ($s in (Get-AzSubscription -ErrorAction SilentlyContinue)) { $subNameMap[$s.Id] = $s.Name }
function Resolve-SubName {
    param([string]$Id)
    if ($Id -and $subNameMap.ContainsKey($Id)) { return $subNameMap[$Id] }
    return $Id
}

if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Install-Module ImportExcel -Scope CurrentUser -Force
}
Import-Module ImportExcel
Import-Module Az.Monitor
$metricContext = Get-AzContext -ErrorAction Stop

# Keep direct phase runs readable without changing the user's persistent Az configuration.
try {
    Update-AzConfig -DisplayBreakingChangeWarning $false -AppliesTo Az.Monitor -Scope Process -ErrorAction Stop | Out-Null
} catch {
    Write-Warning "Could not suppress Az.Monitor future breaking-change notices for this run: $($_.Exception.Message)"
}

function Export-Sheet {
    param([object[]]$Data, [string]$Sheet)
    if ($Data.Count -eq 0) { $Data = @([PSCustomObject]@{ Result = "No data found" }) }
    $Data | Export-Excel -Path $outputFile -WorksheetName $Sheet -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow -TableStyle Medium6
    Write-Host "  [$Sheet] $($Data.Count) rows" -ForegroundColor Gray
}

# ─── Resource Graph retry + full pagination (avoids silently truncating at 1000 resources
# per category once resource counts grow across up to 250 subscriptions) ──
function Test-TransientAzureError {
    param($ErrorRecord)
    $statusCode = 0
    try { $statusCode = [int]$ErrorRecord.Exception.Response.StatusCode } catch { }
    if ($statusCode -in 429, 408, 500, 502, 503, 504) { return $true }
    return $ErrorRecord.Exception.Message -match '429|too many requests|throttl|gateway timeout|server error|service unavailable'
}

function Get-AllResourceGraphRows {
    param([string]$Query, [int]$MaxAttempts = 6)
    $all = [System.Collections.Generic.List[object]]::new()
    $skip = $null
    do {
        $p = @{ Query = $Query; Subscription = $subscriptionIds; First = 1000; DefaultProfile = $metricContext }
        if ($skip) { $p['SkipToken'] = $skip }
        $attempt = 0
        do {
            try {
                $r = Search-AzGraph @p -ErrorAction Stop
                break
            } catch {
                $attempt++
                if ($attempt -ge $MaxAttempts -or -not (Test-TransientAzureError $_)) { throw }
                $delaySeconds = [math]::Min(60, [math]::Pow(2, $attempt))
                Write-Host "  Resource Graph throttled or unavailable. Retrying in $delaySeconds seconds (attempt $attempt/$MaxAttempts)..." -ForegroundColor DarkYellow
                Start-Sleep -Seconds $delaySeconds
            }
        } while ($true)
        foreach ($row in @($r.Data)) { $all.Add($row) }
        $skip = $r.SkipToken
    } while ($skip)
    return $all.ToArray()
}

function Get-AvgMetric {
    param([string]$ResourceId, [string]$MetricName, [string]$Aggregation = "Average", $DefaultProfile)
    $attempt = 0
    do {
        try {
            $metric = Get-AzMetric -ResourceId $ResourceId -MetricName $MetricName `
                -StartTime $startTime -EndTime $endTime -AggregationType $Aggregation `
                -TimeGrain 1.00:00:00 -DefaultProfile $DefaultProfile -WarningAction SilentlyContinue -ErrorAction Stop
            $values = $metric.Data | Where-Object { $null -ne $_.Average } | Select-Object -ExpandProperty Average
            if ($values.Count -gt 0) {
                return [math]::Round(($values | Measure-Object -Average).Average, 2)
            }
            Write-Warning "Metric $MetricName (Average) returned no samples for $ResourceId."
            return $null
        } catch {
            $attempt++
            if ($attempt -ge 4 -or -not (Test-TransientAzureError $_)) {
                Write-Warning "Metric $MetricName (Average) unavailable for $ResourceId : $($_.Exception.Message)"
                return $null
            }
            Start-Sleep -Seconds ([math]::Min(20, [math]::Pow(2, $attempt)))
        }
    } while ($true)
}

function Get-MaxMetric {
    param([string]$ResourceId, [string]$MetricName, $DefaultProfile)
    $attempt = 0
    do {
        try {
            $metric = Get-AzMetric -ResourceId $ResourceId -MetricName $MetricName `
                -StartTime $startTime -EndTime $endTime -AggregationType Maximum `
                -TimeGrain 1.00:00:00 -DefaultProfile $DefaultProfile -WarningAction SilentlyContinue -ErrorAction Stop
            $values = $metric.Data | Where-Object { $null -ne $_.Maximum } | Select-Object -ExpandProperty Maximum
            if ($values.Count -gt 0) {
                return [math]::Round(($values | Measure-Object -Maximum).Maximum, 2)
            }
            Write-Warning "Metric $MetricName (Maximum) returned no samples for $ResourceId."
            return $null
        } catch {
            $attempt++
            if ($attempt -ge 4 -or -not (Test-TransientAzureError $_)) {
                Write-Warning "Metric $MetricName (Maximum) unavailable for $ResourceId : $($_.Exception.Message)"
                return $null
            }
            Start-Sleep -Seconds ([math]::Min(20, [math]::Pow(2, $attempt)))
        }
    } while ($true)
}

function Get-AverageMetricBatch {
    param([string]$ResourceId, [string[]]$MetricNames, $DefaultProfile)
    # Get-AzMetric supports multiple names, but only ONE AggregationType. Batch
    # identical daily Average queries; never substitute Average for Maximum.
    $attempt = 0
    do {
        try {
            $metrics = @(Get-AzMetric -ResourceId $ResourceId -MetricName $MetricNames `
                -StartTime $startTime -EndTime $endTime -AggregationType Average `
                -TimeGrain 1.00:00:00 -DefaultProfile $DefaultProfile -WarningAction SilentlyContinue -ErrorAction Stop
            )
            $result = @{}
            foreach ($name in $MetricNames) {
                $matches = @($metrics | Where-Object { $_.Name.Value -eq $name -or $_.Name -eq $name })
                if ($matches.Count -eq 1) {
                    $values = @($matches[0].Data | Where-Object { $null -ne $_.Average } | Select-Object -ExpandProperty Average)
                    if ($values.Count -gt 0) {
                        $result[$name] = [math]::Round(($values | Measure-Object -Average).Average, 2)
                    } else {
                        Write-Warning "Metric $name (Average) returned no samples for $ResourceId."
                        $result[$name] = $null
                    }
                } else {
                    # A missing response isn't proof of no samples; query individually.
                    $result[$name] = Get-AvgMetric -ResourceId $ResourceId -MetricName $name -DefaultProfile $DefaultProfile
                }
            }
            return $result
        } catch {
            $attempt++
            if ($attempt -ge 4 -or -not (Test-TransientAzureError $_)) { break }
            Start-Sleep -Seconds ([math]::Min(20, [math]::Pow(2, $attempt)))
        }
    } while ($true)
    # Unsupported/denied names must not suppress a healthy sibling metric or
    # replace its individual error/no-samples warning with a batch error.
    $result = @{}
    foreach ($name in $MetricNames) {
        $result[$name] = Get-AvgMetric -ResourceId $ResourceId -MetricName $name -DefaultProfile $DefaultProfile
    }
    return $result
}

function Get-MetricDiagnosticCoverage {
    param([string]$ResourceId, $DefaultProfile)
    try {
        $attempt = 0
        do {
            try {
                $diag = Get-AzDiagnosticSetting -ResourceId $ResourceId -DefaultProfile $DefaultProfile -ErrorAction Stop
                break
            } catch {
                $attempt++
                if ($attempt -ge 4 -or -not (Test-TransientAzureError $_)) { throw }
                Start-Sleep -Seconds ([math]::Min(20, [math]::Pow(2, $attempt)))
            }
        } while ($true)
        $hasDiag = $diag.Count -gt 0
        $destinations = if ($hasDiag) {
            ($diag | ForEach-Object {
                $d = @()
                if ($_.WorkspaceId) { $d += "LogAnalytics" }
                if ($_.StorageAccountId) { $d += "Storage" }
                if ($_.EventHubAuthorizationRuleId) { $d += "EventHub" }
                $d -join "+"
            }) -join "; "
        } else { "None" }
    } catch {
        Write-Warning "Diagnostic settings unavailable for $($ResourceId): $($_.Exception.Message)"
        $hasDiag = $false
        $destinations = "Error/NotSupported"
    }
    return [PSCustomObject]@{ HasDiagnostics = $hasDiag; Destinations = $destinations }
}

function Get-MetricsThrottleLimit {
    # A metrics-only override takes precedence over the launcher's shared setting.
    $setting = if ($env:AZWORKSHOP_METRICS_THROTTLE) { 'AZWORKSHOP_METRICS_THROTTLE' } else { 'AZWORKSHOP_COLLECTION_THROTTLE' }
    $configured = [Environment]::GetEnvironmentVariable($setting)
    if (-not $configured) { return 4 }
    $parsed = 0
    if (-not [int]::TryParse($configured, [ref]$parsed) -or $parsed -lt 1 -or $parsed -gt 16) {
        throw "$setting must be an integer between 1 and 16."
    }
    return $parsed
}

function Invoke-MetricResourceCollection {
    param(
        [object[]]$Resources,
        [ValidateSet('VM', 'SQL', 'AppPlan', 'Storage', 'Diagnostics')][string]$Kind,
        $DefaultProfile,
        [datetime]$StartTime,
        [datetime]$EndTime,
        [ValidateRange(1, 16)][int]$ThrottleLimit = (Get-MetricsThrottleLimit)
    )
    if ($Resources.Count -eq 0) { return }
    $limit = $ThrottleLimit
    $state = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
    $state.ImportPSModule(@((Get-Command Get-AzMetric -ErrorAction Stop).Module.Path))
    foreach ($name in @('Test-TransientAzureError', 'Get-AvgMetric', 'Get-MaxMetric', 'Get-AverageMetricBatch', 'Get-MetricDiagnosticCoverage')) {
        $entry = [System.Management.Automation.Runspaces.SessionStateFunctionEntry]::new($name, (Get-Item "Function:\$name").Definition)
        $state.Commands.Add($entry)
    }
    $worker = {
        param($resource, $kind, $profile, $startTime, $endTime)
        $records = @(& {
            switch ($kind) {
                VM {
                    $average = Get-AvgMetric -ResourceId $resource.id -MetricName 'Percentage CPU' -DefaultProfile $profile
                    $maximum = Get-MaxMetric -ResourceId $resource.id -MetricName 'Percentage CPU' -DefaultProfile $profile
                    @{ Average = $average; Maximum = $maximum }
                }
                SQL {
                    $dtu = Get-AvgMetric -ResourceId $resource.id -MetricName 'dtu_consumption_percent' -DefaultProfile $profile
                    $cpu = if ($null -eq $dtu) { Get-AvgMetric -ResourceId $resource.id -MetricName 'cpu_percent' -DefaultProfile $profile } else { $null }
                    $storage = Get-AvgMetric -ResourceId $resource.id -MetricName 'storage_percent' -DefaultProfile $profile
                    @{ DTU = $dtu; CPU = $cpu; Storage = $storage }
                }
                AppPlan {
                    $values = Get-AverageMetricBatch -ResourceId $resource.id -MetricNames CpuPercentage, MemoryPercentage -DefaultProfile $profile
                    @{ CPU = $values.CpuPercentage; Memory = $values.MemoryPercentage }
                }
                Storage {
                    $values = Get-AverageMetricBatch -ResourceId $resource.id -MetricNames Transactions, Availability -DefaultProfile $profile
                    @{ Transactions = $values.Transactions; Availability = $values.Availability }
                }
                Diagnostics { Get-MetricDiagnosticCoverage -ResourceId $resource.id -DefaultProfile $profile }
            }
        } 3>&1)
        # Carry warnings as data across the runspace boundary. Forwarding the host's
        # warning stream directly can interleave or lose warnings under redirection.
        [PSCustomObject]@{
            Data = @($records | Where-Object { $_ -isnot [System.Management.Automation.WarningRecord] })[0]
            Warnings = @($records | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object Message)
        }
    }
    $pool = [runspacefactory]::CreateRunspacePool(1, $limit, $state, $Host)
    $pending = [System.Collections.Generic.Queue[object]]::new()
    try {
        $pool.Open()
        $next = 0
        while ($next -lt $Resources.Count -or $pending.Count -gt 0) {
            # Bound submitted work as well as running requests. Results and warnings
            # are replayed in inventory order; Excel/pricing stay on the caller thread.
            while ($next -lt $Resources.Count -and $pending.Count -lt $limit) {
                $ps = [powershell]::Create()
                $ps.RunspacePool = $pool
                [void]$ps.AddScript($worker.ToString()).AddArgument($Resources[$next]).AddArgument($Kind).AddArgument($DefaultProfile).AddArgument($StartTime).AddArgument($EndTime)
                try { $handle = $ps.BeginInvoke() } catch { $ps.Dispose(); throw }
                $pending.Enqueue([PSCustomObject]@{ PowerShell = $ps; Handle = $handle })
                $next++
            }
            $job = $pending.Dequeue()
            try {
                $result = @($job.PowerShell.EndInvoke($job.Handle))
                foreach ($warning in $job.PowerShell.Streams.Warning) { Write-Warning $warning.Message }
                if ($job.PowerShell.HadErrors) { throw $job.PowerShell.Streams.Error[0] }
                foreach ($warning in $result[0].Warnings) { Write-Warning $warning }
                $result[0].Data
            } finally { $job.PowerShell.Dispose() }
        }
    } finally {
        foreach ($job in $pending) { $job.PowerShell.Stop(); $job.PowerShell.Dispose() }
        $pool.Dispose()
    }
}

# ─── Azure Retail Prices API - best-effort cost/target-SKU estimate for right-sizing ────
# Public, unauthenticated. Retail (list) pricing only - no reservations/Hybrid Benefit/
# negotiated discounts applied, so treat the numbers as estimates, not an invoice.
$_priceCache = @{}
$_HoursPerMonth = 730
$_AppServiceSkuFamilies = @(
    @("B1", "B2", "B3")
    @("S1", "S2", "S3")
    @("P1V2", "P2V2", "P3V2")
    @("P0V3", "P1V3", "P2V3", "P3V3")
    @("P0MV3", "P1MV3", "P2MV3", "P3MV3")
    @("I1V2", "I2V2", "I3V2")
    @("I1MV2", "I2MV2", "I3MV2")
)

function Get-SmallerAppServiceSku {
    param([string]$SkuName)
    if (-not $SkuName) { return $null }
    $normalized = $SkuName.Trim().ToUpperInvariant()
    foreach ($family in $_AppServiceSkuFamilies) {
        $idx = [array]::IndexOf($family, $normalized)
        if ($idx -ge 0) { return $(if ($idx -gt 0) { $family[$idx - 1] } else { $null }) }
    }
    return $null
}

function Get-AppServicePlanMonthlyCost {
    param([string]$SkuName, [string]$Region, [int]$Workers = 1)
    if (-not $SkuName -or -not $Region) { return $null }
    $key = "$($SkuName.Trim().ToUpperInvariant())|$($Region.Trim().ToLowerInvariant())"
    if (-not $_priceCache.ContainsKey($key)) {
        $filt = "serviceName eq 'Azure App Service' and armRegionName eq '$($Region.Trim().ToLowerInvariant())' and armSkuName eq '$($SkuName.Trim().ToUpperInvariant())' and priceType eq 'Consumption'"
        try {
            $resp = Invoke-RestMethod -Uri "https://prices.azure.com/api/retail/prices" -Body @{ '$filter' = $filt } -Method Get -TimeoutSec 20
            $prices = @($resp.Items | Where-Object { $null -ne $_.retailPrice } | Select-Object -ExpandProperty retailPrice)
            $currency = if ($resp.Items.Count -gt 0) { $resp.Items[0].currencyCode } else { $null }
            if ($prices.Count -eq 0) {
                Write-Warning "Retail price query returned no matching prices for SKU $SkuName in $Region."
            }
            $_priceCache[$key] = [PSCustomObject]@{ Hourly = $(if ($prices.Count -gt 0) { ($prices | Measure-Object -Minimum).Minimum } else { $null }); Currency = $currency }
        } catch {
            Write-Warning "Retail price unavailable for SKU $SkuName in $Region : $($_.Exception.Message)"
            $_priceCache[$key] = [PSCustomObject]@{ Hourly = $null; Currency = $null }
        }
    }
    $cached = $_priceCache[$key]
    if ($null -eq $cached.Hourly) { return $null }
    return [PSCustomObject]@{
        MonthlyCost = [math]::Round($cached.Hourly * $_HoursPerMonth * [math]::Max($Workers, 1), 2)
        Currency    = $cached.Currency
    }
}

Write-Host "`n=== Azure Metrics Discovery (Last $daysBack days) ===" -ForegroundColor Cyan
Write-Host "Output: $outputFile`n" -ForegroundColor Yellow

# ─── 1. VM Right-Sizing ──────────────────────────────────────────────────────
Write-Host "[1/6] VM CPU & Memory Utilization..." -ForegroundColor Green

$vms = Get-AllResourceGraphRows -Query '
resources
| where type == "microsoft.compute/virtualmachines"
| where properties.extended.instanceView.powerState.displayStatus == "VM running"
| project id, name, resourceGroup, subscriptionId, location,
          vmSize=properties.hardwareProfile.vmSize
| order by name asc'

$vmMetrics = @()
$vmReadings = @(Invoke-MetricResourceCollection -Resources @($vms) -Kind VM -DefaultProfile $metricContext -StartTime $startTime -EndTime $endTime)
$i = 0
foreach ($vm in $vms) {
    $i++
    Write-Progress -Activity "Querying VM metrics" -Status "$i of $($vms.Count): $($vm.name)" -PercentComplete (($i/$vms.Count)*100)

    $cpuAvg = $vmReadings[$i - 1].Average
    $cpuMax = $vmReadings[$i - 1].Maximum

    $sizing = if ($null -eq $cpuAvg) { "No data" }
              elseif ($cpuAvg -lt 5)  { "Idle (<5%)" }
              elseif ($cpuAvg -lt 15) { "Underutilized (<15%)" }
              elseif ($cpuAvg -lt 80) { "Right-sized" }
              else                    { "Saturated (>80%)" }

    $vmMetrics += [PSCustomObject]@{
        Name          = $vm.name
        ResourceGroup = $vm.resourceGroup
        Subscription  = Resolve-SubName $vm.subscriptionId
        Location      = $vm.location
        VMSize        = $vm.vmSize
        AvgCPU_Pct    = $cpuAvg
        MaxCPU_Pct    = $cpuMax
        Assessment    = $sizing
        ResourceId    = $vm.id
    }
}
Write-Progress -Activity "Querying VM metrics" -Completed
Export-Sheet -Data $vmMetrics -Sheet "VM_RightSizing"

# ─── 2. SQL Database Utilization ─────────────────────────────────────────────
Write-Host "[2/6] SQL Database DTU/CPU Usage..." -ForegroundColor Green

$sqlDbs = Get-AllResourceGraphRows -Query '
resources
| where type == "microsoft.sql/servers/databases"
| where name != "master"
| project id, name, resourceGroup, subscriptionId, location,
          skuName=sku.name, skuTier=sku.tier
| order by name asc'

$sqlMetrics = @()
$sqlReadings = @(Invoke-MetricResourceCollection -Resources @($sqlDbs) -Kind SQL -DefaultProfile $metricContext -StartTime $startTime -EndTime $endTime)
$i = 0
foreach ($db in $sqlDbs) {
    $i++
    Write-Progress -Activity "Querying SQL metrics" -Status "$i of $($sqlDbs.Count): $($db.name)" -PercentComplete (($i/$sqlDbs.Count)*100)

    $dtuAvg = $sqlReadings[$i - 1].DTU
    $cpuAvg = $sqlReadings[$i - 1].CPU
    $storageUsed = $sqlReadings[$i - 1].Storage

    $usageMetric = if ($null -ne $dtuAvg) { $dtuAvg } else { $cpuAvg }
    $metricType = if ($null -ne $dtuAvg) { "DTU%" } else { "CPU%" }

    $sizing = if ($null -eq $usageMetric) { "No data" }
              elseif ($usageMetric -lt 10) { "Oversized (<10%)" }
              elseif ($usageMetric -lt 30) { "Underutilized (<30%)" }
              elseif ($usageMetric -lt 80) { "Right-sized" }
              else                         { "Saturated (>80%)" }

    $sqlMetrics += [PSCustomObject]@{
        Name          = $db.name
        ResourceGroup = $db.resourceGroup
        Subscription  = Resolve-SubName $db.subscriptionId
        SKU           = $db.skuName
        Tier          = $db.skuTier
        MetricType    = $metricType
        AvgUsage_Pct  = $usageMetric
        Storage_Pct   = $storageUsed
        Assessment    = $sizing
        ResourceId    = $db.id
    }
}
Write-Progress -Activity "Querying SQL metrics" -Completed
Export-Sheet -Data $sqlMetrics -Sheet "SQL_RightSizing"

# ─── 3. App Service Plan Utilization ─────────────────────────────────────────
Write-Host "[3/6] App Service Plan CPU..." -ForegroundColor Green

$plans = Get-AllResourceGraphRows -Query '
resources
| where type == "microsoft.web/serverfarms"
| where sku.tier != "Free" and sku.tier != "Shared"
| project id, name, resourceGroup, subscriptionId, location,
          skuName=sku.name, skuTier=sku.tier, workers=properties.numberOfWorkers
| order by name asc'

$planMetrics = @()
$planReadings = @(Invoke-MetricResourceCollection -Resources @($plans) -Kind AppPlan -DefaultProfile $metricContext -StartTime $startTime -EndTime $endTime)
$i = 0
foreach ($plan in $plans) {
    $i++
    Write-Progress -Activity "Querying App Plan metrics" -Status "$i of $($plans.Count): $($plan.name)" -PercentComplete (($i/$plans.Count)*100)

    $cpuAvg = $planReadings[$i - 1].CPU
    $memAvg = $planReadings[$i - 1].Memory

    $sizing = if ($null -eq $cpuAvg) { "No data" }
              elseif ($cpuAvg -lt 5)  { "Idle (<5%)" }
              elseif ($cpuAvg -lt 20) { "Underutilized (<20%)" }
              elseif ($cpuAvg -lt 80) { "Right-sized" }
              else                    { "Saturated (>80%)" }

    $targetSku = $null
    $currentCost = $null; $targetCost = $null; $costCurrency = $null
    if ($sizing -eq "Idle (<5%)" -or $sizing -eq "Underutilized (<20%)") {
        $targetSku = Get-SmallerAppServiceSku -SkuName $plan.skuName
        $currentPricing = Get-AppServicePlanMonthlyCost -SkuName $plan.skuName -Region $plan.location -Workers $plan.workers
        if ($currentPricing) { $currentCost = $currentPricing.MonthlyCost; $costCurrency = $currentPricing.Currency }
        if ($targetSku) {
            $targetPricing = Get-AppServicePlanMonthlyCost -SkuName $targetSku -Region $plan.location -Workers $plan.workers
            if ($targetPricing) { $targetCost = $targetPricing.MonthlyCost }
        }
    }
    $monthlySavings = if ($null -ne $currentCost -and $null -ne $targetCost) { [math]::Round($currentCost - $targetCost, 2) } else { $null }

    $planMetrics += [PSCustomObject]@{
        Name                 = $plan.name
        ResourceGroup        = $plan.resourceGroup
        Subscription         = Resolve-SubName $plan.subscriptionId
        SKU                  = $plan.skuName
        Tier                 = $plan.skuTier
        Workers              = $plan.workers
        AvgCPU_Pct           = $cpuAvg
        AvgMemory_Pct        = $memAvg
        Assessment           = $sizing
        TargetSKU            = $targetSku
        CurrentMonthlyCost   = $currentCost
        EstMonthlySavings    = $monthlySavings
        EstAnnualSavings     = $(if ($null -ne $monthlySavings) { [math]::Round($monthlySavings * 12, 2) } else { $null })
        Currency             = $costCurrency
        ResourceId           = $plan.id
    }
}
Write-Progress -Activity "Querying App Plan metrics" -Completed
Export-Sheet -Data $planMetrics -Sheet "AppPlan_RightSizing"

# ─── 4. Storage Account Activity ─────────────────────────────────────────────
Write-Host "[4/6] Storage Account Activity..." -ForegroundColor Green

$storageAccounts = Get-AllResourceGraphRows -Query '
resources
| where type == "microsoft.storage/storageaccounts"
| project id, name, resourceGroup, subscriptionId, location, skuName=sku.name
| order by name asc'

$storageMetrics = @()
$storageReadings = @(Invoke-MetricResourceCollection -Resources @($storageAccounts) -Kind Storage -DefaultProfile $metricContext -StartTime $startTime -EndTime $endTime)
$i = 0
foreach ($sa in $storageAccounts) {
    $i++
    Write-Progress -Activity "Querying Storage metrics" -Status "$i of $($storageAccounts.Count): $($sa.name)" -PercentComplete (($i/$storageAccounts.Count)*100)

    $transactions = $storageReadings[$i - 1].Transactions
    $availability = $storageReadings[$i - 1].Availability

    $activity = if ($null -eq $transactions) { "No data" }
                elseif ($transactions -eq 0)  { "Zero activity" }
                elseif ($transactions -lt 10) { "Minimal activity" }
                else                          { "Active" }

    $storageMetrics += [PSCustomObject]@{
        Name             = $sa.name
        ResourceGroup    = $sa.resourceGroup
        Subscription     = Resolve-SubName $sa.subscriptionId
        SKU              = $sa.skuName
        AvgDailyTxns     = $transactions
        Availability_Pct = $availability
        Assessment       = $activity
        ResourceId       = $sa.id
    }
}
Write-Progress -Activity "Querying Storage metrics" -Completed
Export-Sheet -Data $storageMetrics -Sheet "Storage_Activity"

# ─── 5. Diagnostic Settings Coverage ────────────────────────────────────────
Write-Host "[5/6] Diagnostic Settings Coverage (ARG)..." -ForegroundColor Green

$diagCoverage = Get-AllResourceGraphRows -Query '
resources
| where type in ("microsoft.compute/virtualmachines",
                 "microsoft.web/sites",
                 "microsoft.sql/servers/databases",
                 "microsoft.network/applicationgateways",
                 "microsoft.network/azurefirewalls",
                 "microsoft.keyvault/vaults",
                 "microsoft.containerservice/managedclusters")
| project id, name, type, resourceGroup, subscriptionId, location
| order by type asc, name asc'

$diagResults = @()
$diagReadings = @(Invoke-MetricResourceCollection -Resources @($diagCoverage) -Kind Diagnostics -DefaultProfile $metricContext -StartTime $startTime -EndTime $endTime)
$i = 0
foreach ($res in $diagCoverage) {
    $i++
    Write-Progress -Activity "Checking Diagnostic Settings" -Status "$i of $($diagCoverage.Count): $($res.name)" -PercentComplete (($i/$diagCoverage.Count)*100)

    $hasDiag = $diagReadings[$i - 1].HasDiagnostics
    $destinations = $diagReadings[$i - 1].Destinations

    $diagResults += [PSCustomObject]@{
        Name           = $res.name
        Type           = $res.type
        ResourceGroup  = $res.resourceGroup
        Subscription   = Resolve-SubName $res.subscriptionId
        HasDiagnostics = $hasDiag
        Destinations   = $destinations
        Gap            = if (-not $hasDiag) { "No diagnostics configured" } else { "OK" }
        ResourceId     = $res.id
    }
}
Write-Progress -Activity "Checking Diagnostic Settings" -Completed
Export-Sheet -Data $diagResults -Sheet "DiagnosticsCoverage"

# ─── 6. Alert Rules Coverage ────────────────────────────────────────────────
Write-Host "[6/6] Alert Rules Summary (ARG)..." -ForegroundColor Green

$alertSummary = Get-AllResourceGraphRows -Query '
resources
| where type in ("microsoft.insights/metricalerts",
                 "microsoft.insights/activitylogalerts",
                 "microsoft.insights/scheduledqueryrules")
| extend enabled = properties.enabled,
         severity = properties.severity,
         targetResourceType = tostring(properties.targetResourceType),
         scopes = tostring(properties.scopes),
         description_ = tostring(properties.description)
| project id, name, type, resourceGroup, subscriptionId, enabled, severity,
          targetResourceType, scopes, description_
| order by type asc, name asc'

# ARG only returns a continuation token when id is projected. Keep it for paging,
# then remove it so the existing AlertRules workbook schema is unchanged.
$alertRows = @($alertSummary | Select-Object name, type, resourceGroup, subscriptionId, enabled, severity, targetResourceType, scopes, description_)
Export-Sheet -Data $alertRows -Sheet "AlertRules"

# ─── Done ────────────────────────────────────────────────────────────────────
Write-Host "`n✅ Metrics discovery complete!" -ForegroundColor Green
Write-Host "📁 File: $outputFile" -ForegroundColor Cyan
Write-Host @"

Tabs generated:
  1. VM_RightSizing       - CPU utilization & sizing assessment
  2. SQL_RightSizing      - DTU/CPU usage per database
  3. AppPlan_RightSizing  - App Service Plan utilization
  4. Storage_Activity     - Accounts with zero/minimal activity
  5. DiagnosticsCoverage  - Resources missing diagnostic settings
  6. AlertRules           - All configured alert rules

Note: This script queries metrics per-resource, so it takes
longer than the Resource Graph-only scripts (~1-3 min per 100 resources).
"@ -ForegroundColor Yellow

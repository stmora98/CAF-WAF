# Run with: pwsh -NoProfile -File .\tests\Test-MetricsCollection.ps1
# No Azure authentication, modules, network, installations or Pester required.
$ErrorActionPreference = 'Stop'
$collector = Join-Path $PSScriptRoot '..\powershell\Invoke-AzureMetrics-CloudShell.ps1'
$source = Get-Content -LiteralPath $collector -Raw
$parseErrors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseInput($source, [ref]$null, [ref]$parseErrors)
if ($parseErrors.Count) { throw ($parseErrors -join "`n") }
foreach ($function in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false)) {
    . ([scriptblock]::Create($function.Extent.Text))
}

if (-not ('MetricsTestState' -as [type])) {
    Add-Type @'
using System;
using System.Collections.Concurrent;
using System.Threading;
public static class MetricsTestState {
    public static ConcurrentQueue<object> Calls = new ConcurrentQueue<object>();
    public static ConcurrentQueue<int> Sleeps = new ConcurrentQueue<int>();
    public static ConcurrentDictionary<string,int> Attempts = new ConcurrentDictionary<string,int>();
    public static string BatchMode = "Normal";
    public static int Active, Peak;
    public static void Enter() {
        int n = Interlocked.Increment(ref Active), previous;
        do { previous = Peak; if (n <= previous) break; }
        while (Interlocked.CompareExchange(ref Peak, n, previous) != previous);
    }
    public static void Exit() { Interlocked.Decrement(ref Active); }
    public static void Reset() {
        if (Active != 0) throw new Exception("Leaked active requests");
        Calls = new ConcurrentQueue<object>(); Sleeps = new ConcurrentQueue<int>();
        Attempts = new ConcurrentDictionary<string,int>(); Peak = 0; BatchMode = "Normal";
    }
}
'@
}
Import-Module (Join-Path $PSScriptRoot 'MetricsMocks.psm1') -Force

function Assert-True {
    param([bool]$Condition, [string]$Message)
    if (-not $Condition) { throw $Message }
}
function Assert-Equal {
    param($Actual, $Expected, [string]$Message)
    $a = ConvertTo-Json -InputObject $Actual -Depth 30 -Compress
    $e = ConvertTo-Json -InputObject $Expected -Depth 30 -Compress
    if ($a -cne $e) { throw "$Message`nExpected: $e`nActual:   $a" }
}

$profile = [PSCustomObject]@{ Marker = 'immutable-test-profile'; Subscription = 'unchanged' }
$startTime = [datetime]'2026-09-01T00:00:00Z'
$endTime = [datetime]'2026-10-01T00:00:00Z'

function Invoke-OfflineCollection {
    param([string]$Kind, [string[]]$Ids, [int]$Throttle = 3)
    $resources = @($Ids | ForEach-Object { [PSCustomObject]@{ id = $_ } })
    $records = @(Invoke-MetricResourceCollection -Resources $resources -Kind $Kind -DefaultProfile $profile -StartTime $startTime -EndTime $endTime -ThrottleLimit $Throttle 3>&1)
    [PSCustomObject]@{
        Data = @($records | Where-Object { $_ -isnot [System.Management.Automation.WarningRecord] })
        Warnings = @($records | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object Message)
    }
}

# Reference reductions use the pre-optimization per-metric command order and math.
function Invoke-SequentialReference {
    param([string]$Kind, [string[]]$Ids)
    $records = @(& {
        foreach ($id in $Ids) {
            switch ($Kind) {
                VM {
                    $avg = Get-AvgMetric $id 'Percentage CPU' -DefaultProfile $profile
                    $max = Get-MaxMetric $id 'Percentage CPU' -DefaultProfile $profile
                    [PSCustomObject]@{ Average = $avg; Maximum = $max }
                }
                SQL {
                    $dtu = Get-AvgMetric $id 'dtu_consumption_percent' -DefaultProfile $profile
                    $cpu = if ($null -eq $dtu) { Get-AvgMetric $id 'cpu_percent' -DefaultProfile $profile } else { $null }
                    $storage = Get-AvgMetric $id 'storage_percent' -DefaultProfile $profile
                    [PSCustomObject]@{ DTU = $dtu; CPU = $cpu; Storage = $storage }
                }
                AppPlan {
                    $cpu = Get-AvgMetric $id CpuPercentage -DefaultProfile $profile
                    $memory = Get-AvgMetric $id MemoryPercentage -DefaultProfile $profile
                    [PSCustomObject]@{ CPU = $cpu; Memory = $memory }
                }
                Storage {
                    $tx = Get-AvgMetric $id Transactions -DefaultProfile $profile
                    $availability = Get-AvgMetric $id Availability -DefaultProfile $profile
                    [PSCustomObject]@{ Transactions = $tx; Availability = $availability }
                }
                Diagnostics { Get-MetricDiagnosticCoverage $id -DefaultProfile $profile }
            }
        }
    } 3>&1)
    [PSCustomObject]@{
        Data = @($records | Where-Object { $_ -isnot [System.Management.Automation.WarningRecord] })
        Warnings = @($records | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object Message)
    }
}

function ConvertTo-CanonicalReading {
    param([object[]]$Rows)
    @($Rows | ForEach-Object {
        $row = $_
        $names = if ($row -is [System.Collections.IDictionary]) { @($row.Keys | Sort-Object) } else { @($row.PSObject.Properties.Name | Sort-Object) }
        $ordered = [ordered]@{}
        foreach ($name in $names) { $ordered[$name] = $row.$name }
        [PSCustomObject]$ordered
    })
}

function Invoke-OfflineWorkbook {
    param([string]$SourceText, [switch]$Empty)
    $sheets = [System.Collections.Generic.List[object]]::new()
    $graphPages = [System.Collections.Generic.List[string]]::new()
    $pricingCalls = [System.Collections.Generic.List[string]]::new()
    $callerThread = [System.Threading.Thread]::CurrentThread.ManagedThreadId
    $ProgressPreference = 'SilentlyContinue'
    function Import-Module { param($Name) }
    function Get-Module { param([switch]$ListAvailable, $Name) [PSCustomObject]@{ Name = $Name } }
    function Install-Module { throw 'Offline tests must never install modules' }
    function Get-AzContext { [CmdletBinding()]param() $profile }
    function Get-AzSubscription {
        [CmdletBinding()]param()
        [PSCustomObject]@{ Id = 'sub-a'; Name = 'Subscription A'; State = 'Enabled' }
        [PSCustomObject]@{ Id = 'sub-b'; Name = 'Subscription B'; State = 'Enabled' }
    }
    function Update-AzConfig { [CmdletBinding()]param($DisplayBreakingChangeWarning, $AppliesTo, $Scope) }
    function Write-Host { param([Parameter(ValueFromRemainingArguments)]$Arguments, $ForegroundColor) }
    function Write-Progress { param($Activity, $Status, $PercentComplete, [switch]$Completed) }
    function Invoke-RestMethod {
        param($Uri, $Body, $Method, $TimeoutSec)
        $pricingCalls.Add($Body['$filter'])
        [PSCustomObject]@{ Items = @([PSCustomObject]@{ retailPrice = 0.1; currencyCode = 'USD' }) }
    }
    function Export-Excel {
        [CmdletBinding()]
        param(
            [Parameter(ValueFromPipeline)]$InputObject,
            $Path, $WorksheetName, [switch]$AutoSize, [switch]$AutoFilter,
            [switch]$FreezeTopRow, [switch]$BoldTopRow, $TableStyle
        )
        begin { $rows = [System.Collections.Generic.List[object]]::new() }
        process { $rows.Add($InputObject) }
        end {
            Assert-Equal ([System.Threading.Thread]::CurrentThread.ManagedThreadId) $callerThread 'Excel moved off the caller thread'
            Assert-Equal ([MetricsTestState]::Active) 0 'Excel ran before Azure workers completed'
            $sheets.Add([PSCustomObject]@{ Name = $WorksheetName; Rows = $rows.ToArray() })
        }
    }
    function Search-AzGraph {
        [CmdletBinding()]param($Query, $Subscription, $First, $SkipToken, $DefaultProfile)
        Assert-True ([object]::ReferenceEquals($DefaultProfile, $profile)) 'Full collector inventory lost its auth context'
        Assert-Equal $Subscription @('sub-a', 'sub-b') 'Full collector inventory changed subscriptions'
        $kind = if ($Query -match 'properties.extended.instanceView') { 'vm' }
            elseif ($Query -match 'skuTier=sku.tier, workers') { 'plan' }
            elseif ($Query -match 'skuName=sku.name, skuTier=sku.tier') { 'sql' }
            elseif ($Query -match 'skuName=sku.name') { 'storage' }
            elseif ($Query -match 'description_') { 'alert' }
            else { 'diag' }
        $graphPages.Add("$kind|$SkipToken")
        if ($Empty) { return [PSCustomObject]@{ Data = @(); SkipToken = $null } }
        if ($kind -eq 'alert') {
            Assert-True ($Query -match '\| project id, name') 'Alert inventory must project id to receive continuation tokens'
            $inventory = @(1..3 | ForEach-Object {
                [PSCustomObject]@{
                    id = "alert-$_"; name = "Alert $_"; type = 'microsoft.insights/metricalerts'
                    resourceGroup = 'rg'; subscriptionId = 'sub-a'; enabled = $true; severity = 2
                    targetResourceType = 'microsoft.compute/virtualmachines'; scopes = '[]'; description_ = 'offline'
                }
            })
        } else {
            $ids = @("$kind-healthy", "$kind-empty", "$kind-denied", "$kind-transient")
            if ($kind -eq 'sql') { $ids += 'sql-fallback' }
            if ($kind -eq 'plan') { $ids += 'plan-partial' }
            $inventory = @(foreach ($id in $ids) {
                [PSCustomObject]@{
                    id = "/subscriptions/sub-a/resourceGroups/rg/providers/test/$id"; name = $id
                    resourceGroup = 'rg'; subscriptionId = 'sub-a'; location = 'eastus'
                    vmSize = 'Standard_D2s_v5'; skuName = 'S2'; skuTier = 'Standard'; workers = 2
                    type = 'test/resource'
                }
            })
        }
        if (-not $SkipToken) { return [PSCustomObject]@{ Data = $inventory[0..1]; SkipToken = 'page-2' } }
        [PSCustomObject]@{ Data = @($inventory | Select-Object -Skip 2); SkipToken = $null }
    }
    $records = @(& ([scriptblock]::Create($SourceText)) 3>&1)
    [PSCustomObject]@{
        Sheets = $sheets.ToArray()
        Warnings = @($records | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object Message)
        GraphPages = $graphPages.ToArray()
        PricingCalls = $pricingCalls.ToArray()
    }
}

$oldThrottle = $env:AZWORKSHOP_METRICS_THROTTLE
$oldCollectionThrottle = $env:AZWORKSHOP_COLLECTION_THROTTLE
$oldSubscriptions = $env:AZWORKSHOP_SUBSCRIPTION_IDS
$oldOutput = $env:AZWORKSHOP_OUTPUT
try {
    $env:AZWORKSHOP_COLLECTION_THROTTLE = $null
    foreach ($case in @(
        @{ Raw = ''; Expected = 4 }, @{ Raw = '1'; Expected = 1 },
        @{ Raw = '2'; Expected = 2 }, @{ Raw = '16'; Expected = 16 }
    )) {
        $env:AZWORKSHOP_METRICS_THROTTLE = $case.Raw
        Assert-Equal (Get-MetricsThrottleLimit) $case.Expected 'Unsafe throttle configuration'
    }
    foreach ($invalid in @('invalid', '-5', '0', '17', '999', '1.5')) {
        $env:AZWORKSHOP_METRICS_THROTTLE = $invalid
        $caught = $null
        try { Get-MetricsThrottleLimit | Out-Null } catch { $caught = $_ }
        Assert-True ($null -ne $caught -and $caught.Exception.Message -match 'AZWORKSHOP_METRICS_THROTTLE.*1 and 16') 'Invalid metrics throttle must produce an explicit validation error'
    }
    $env:AZWORKSHOP_METRICS_THROTTLE = $null
    $env:AZWORKSHOP_COLLECTION_THROTTLE = '2'
    Assert-Equal (Get-MetricsThrottleLimit) 2 'Shared throttle must apply when metrics override is absent'
    $env:AZWORKSHOP_COLLECTION_THROTTLE = '16'
    Assert-Equal (Get-MetricsThrottleLimit) 16 'Shared throttle must preserve valid values through 16'
    $env:AZWORKSHOP_COLLECTION_THROTTLE = '17'
    $caught = $null
    try { Get-MetricsThrottleLimit | Out-Null } catch { $caught = $_ }
    Assert-True ($null -ne $caught -and $caught.Exception.Message -match 'AZWORKSHOP_COLLECTION_THROTTLE.*1 and 16') 'Invalid shared throttle must produce an explicit validation error'
    $env:AZWORKSHOP_METRICS_THROTTLE = '1'
    Assert-Equal (Get-MetricsThrottleLimit) 1 'Metrics-specific throttle must take precedence'
    $env:AZWORKSHOP_METRICS_THROTTLE = '3'
    foreach ($kind in @('VM', 'SQL', 'AppPlan', 'Storage', 'Diagnostics')) {
        $ids = @("$kind-healthy", "$kind-empty", "$kind-denied", "$kind-transient", "$kind-exhausted")
        if ($kind -eq 'SQL') { $ids += 'sql-fallback' }
        if ($kind -eq 'AppPlan') { $ids += 'app-partial' }
        [MetricsTestState]::Reset()
        $reference = Invoke-SequentialReference $kind $ids
        [MetricsTestState]::Reset()
        $parallel = Invoke-OfflineCollection $kind $ids
        Assert-Equal (ConvertTo-CanonicalReading $parallel.Data) (ConvertTo-CanonicalReading $reference.Data) "$kind data changed"
        Assert-Equal $parallel.Warnings $reference.Warnings "$kind warnings changed"
        if ($kind -eq 'VM') {
            Assert-Equal $parallel.Data[0].Average ([double]10) 'Average must include zero, ignore null and retain two-decimal rounding'
            Assert-Equal $parallel.Data[0].Maximum ([double]90) 'Maximum must not be replaced by an average or summed peak'
            Assert-True ($null -eq $parallel.Data[1].Average -and $null -eq $parallel.Data[1].Maximum) 'Missing samples must remain null'
        }
        Assert-True ([MetricsTestState]::Peak -ge 2 -and [MetricsTestState]::Peak -le 3) "$kind did not run bounded concurrent requests"
        foreach ($call in [MetricsTestState]::Calls.ToArray()) {
            Assert-True ([object]::ReferenceEquals($call.Profile, $profile)) 'Worker did not receive the explicit immutable profile'
            if ($kind -ne 'Diagnostics') {
                Assert-Equal $call.Start $startTime 'Metric start changed'
                Assert-Equal $call.End $endTime 'Metric end changed'
                Assert-Equal $call.Grain ([timespan]'1.00:00:00') 'Daily time grain changed'
            }
        }
        Assert-True (@([MetricsTestState]::Sleeps.ToArray() | Where-Object { $_ -notin 2,4,8 }).Count -eq 0) 'Retry backoff changed'
        Assert-True ([MetricsTestState]::Attempts.Values -contains 4) "$kind exhausted transient errors before four attempts"
        Write-Host "PASS ${kind}: sequential/parallel data and warning equivalence; peak concurrency $([MetricsTestState]::Peak)"
    }

    foreach ($mode in @('Fail', 'Omit')) {
        [MetricsTestState]::Reset()
        [MetricsTestState]::BatchMode = $mode
        $result = Invoke-OfflineCollection AppPlan @('app-healthy', 'app-empty', 'app-partial')
        [MetricsTestState]::Reset()
        $reference = Invoke-SequentialReference AppPlan @('app-healthy', 'app-empty', 'app-partial')
        Assert-Equal (ConvertTo-CanonicalReading $result.Data) (ConvertTo-CanonicalReading $reference.Data) "$mode batch fallback lost data"
        Assert-Equal $result.Warnings $reference.Warnings "$mode batch fallback changed warnings"
    }

    [MetricsTestState]::Reset()
    $serial = Invoke-OfflineCollection VM @(1..4 | ForEach-Object { "vm-$_" }) -Throttle 1
    Assert-Equal ([MetricsTestState]::Peak) 1 'Single-worker throttle must not overlap requests'
    Assert-Equal $serial.Data.Count 4 'Single-worker collection lost rows'
    foreach ($invalid in @(0, 17)) {
        $caught = $null
        try { Invoke-OfflineCollection VM @('vm-invalid') -Throttle $invalid | Out-Null } catch { $caught = $_ }
        Assert-True ($null -ne $caught) 'Direct throttle argument must be validated instead of silently clamped'
    }
    Assert-Equal @(Invoke-MetricResourceCollection -Resources @() -Kind VM -DefaultProfile $profile -StartTime $startTime -EndTime $endTime).Count 0 'Empty inventory changed'

    $ids = @(1..12 | ForEach-Object { "plan-$_" })
    [MetricsTestState]::Reset()
    $timer = [Diagnostics.Stopwatch]::StartNew()
    $null = Invoke-SequentialReference AppPlan $ids
    $timer.Stop()
    $serialMs = $timer.ElapsedMilliseconds
    $serialCalls = [MetricsTestState]::Calls.Count
    [MetricsTestState]::Reset()
    $timer.Restart()
    $result = Invoke-OfflineCollection AppPlan $ids -Throttle 4
    $timer.Stop()
    $parallelMs = $timer.ElapsedMilliseconds
    Assert-Equal ([MetricsTestState]::Calls.Count) 12 'Healthy App Plans should use one batch per resource'
    Assert-Equal $serialCalls 24 'Reference must use two metric requests per App Plan'
    Assert-True ([MetricsTestState]::Peak -ge 2 -and [MetricsTestState]::Peak -le 4) 'Performance test did not overlap requests'
    Write-Host "PASS performance: $serialCalls -> $([MetricsTestState]::Calls.Count) metric calls; peak $([MetricsTestState]::Peak); ${serialMs}ms sequential / ${parallelMs}ms parallel (timing informational)"

    # Exercise the actual pagination helper, including retry without losing SkipToken.
    $subscriptionIds = @('sub-a', 'sub-b')
    $metricContext = $profile
    $script:graphCalls = [System.Collections.Generic.List[object]]::new()
    $script:graphRetry = $false
    function Search-AzGraph {
        [CmdletBinding()]
        param($Query, $Subscription, $First, $SkipToken, $DefaultProfile)
        $script:graphCalls.Add([PSCustomObject]@{ Query = $Query; Subscription = $Subscription; First = $First; Skip = $SkipToken; Profile = $DefaultProfile })
        if ($SkipToken -and -not $script:graphRetry) { $script:graphRetry = $true; throw 'HTTP 429 throttled' }
        if (-not $SkipToken) { return [PSCustomObject]@{ Data = @([PSCustomObject]@{ id = 'a' }); SkipToken = 'page-2' } }
        return [PSCustomObject]@{ Data = @([PSCustomObject]@{ id = 'b' }); SkipToken = $null }
    }
    Assert-Equal @((Get-AllResourceGraphRows -Query 'resources | project id').id) @('a', 'b') 'Pagination lost a page'
    Assert-Equal @($script:graphCalls.Skip) @($null, 'page-2', 'page-2') 'Pagination retry changed continuation'
    foreach ($call in $script:graphCalls) {
        Assert-Equal $call.Subscription $subscriptionIds 'Pagination changed subscription scope'
        Assert-Equal $call.First 1000 'Pagination page size changed'
        Assert-True ([object]::ReferenceEquals($call.Profile, $profile)) 'Inventory query lost explicit profile'
    }
    Assert-Equal $profile.Subscription 'unchanged' 'Authentication context was mutated'
    Assert-True ($source -notmatch '\bSet-AzContext\b') 'Collector must never switch ambient contexts'
    Write-Host 'PASS pagination, retries, immutable context and safe throttle'

    # Run the complete collector twice. Only replace its dispatcher for the
    # sequential reference; all sheet construction, pricing and exports are real.
    $dispatcher = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Invoke-MetricResourceCollection' }, $false)
    $referenceSource = $source.Replace($dispatcher.Extent.Text, @'
function Invoke-MetricResourceCollection {
    param($Resources, $Kind, $DefaultProfile, $StartTime, $EndTime)
    $reference = Invoke-SequentialReference $Kind @($Resources.id)
    foreach ($warning in $reference.Warnings) { Write-Warning $warning }
    $reference.Data
}
'@)
    $env:AZWORKSHOP_SUBSCRIPTION_IDS = 'sub-a,sub-b'
    $env:AZWORKSHOP_OUTPUT = $PSScriptRoot
    [MetricsTestState]::Reset()
    $referenceWorkbook = Invoke-OfflineWorkbook $referenceSource
    [MetricsTestState]::Reset()
    $parallelWorkbook = Invoke-OfflineWorkbook $source
    Assert-Equal $parallelWorkbook.Sheets $referenceWorkbook.Sheets 'Full workbook data/schema/order changed'
    Assert-Equal $parallelWorkbook.Warnings $referenceWorkbook.Warnings 'Full collector warnings changed'
    Assert-Equal $parallelWorkbook.GraphPages $referenceWorkbook.GraphPages 'Full collector inventory coverage changed'
    Assert-Equal $parallelWorkbook.PricingCalls $referenceWorkbook.PricingCalls 'Pricing/cache behavior changed'
    Assert-True ($parallelWorkbook.PricingCalls.Count -gt 0 -and $parallelWorkbook.PricingCalls.Count -le 2) 'Pricing must remain cached and sequential'
    Assert-Equal @($parallelWorkbook.Sheets.Name) @('VM_RightSizing','SQL_RightSizing','AppPlan_RightSizing','Storage_Activity','DiagnosticsCoverage','AlertRules') 'Sheet order changed'
    Assert-Equal $parallelWorkbook.GraphPages.Count 12 'All six inventories must fetch both pages'
    Assert-Equal @($parallelWorkbook.Sheets[-1].Rows[0].PSObject.Properties.Name) @('name','type','resourceGroup','subscriptionId','enabled','severity','targetResourceType','scopes','description_') 'Alert paging leaked id into the workbook schema'
    Assert-Equal $parallelWorkbook.Sheets[0].Rows[0].Subscription 'Subscription A' 'Subscription display names changed'
    [MetricsTestState]::Reset()
    $emptyWorkbook = Invoke-OfflineWorkbook $source -Empty
    Assert-Equal $emptyWorkbook.Sheets.Count 6 'Empty inventories lost worksheets'
    foreach ($sheet in $emptyWorkbook.Sheets) {
        Assert-Equal @($sheet.Rows) @([PSCustomObject]@{ Result = 'No data found' }) 'Empty worksheet placeholder changed'
    }
    Assert-Equal ([MetricsTestState]::Calls.Count) 0 'Empty inventories must not start metric queries'
    Write-Host 'PASS complete standalone collector: six workbook schemas, row order, warning capture, all pages, pricing cache, sequential Excel and empty inventories'
} finally {
    $env:AZWORKSHOP_METRICS_THROTTLE = $oldThrottle
    $env:AZWORKSHOP_COLLECTION_THROTTLE = $oldCollectionThrottle
    $env:AZWORKSHOP_SUBSCRIPTION_IDS = $oldSubscriptions
    $env:AZWORKSHOP_OUTPUT = $oldOutput
    Remove-Module MetricsMocks -ErrorAction SilentlyContinue
}

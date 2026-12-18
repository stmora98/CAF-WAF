$ErrorActionPreference = 'Stop'
foreach ($collector in Get-ChildItem (Join-Path $PSScriptRoot '..\powershell') -Filter '*.ps1') {
    $parseErrors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($collector.FullName, [ref]$null, [ref]$parseErrors)
    if ($parseErrors.Count) {
        $details = $parseErrors | ForEach-Object { "line $($_.Extent.StartLineNumber): $($_.Message)" }
        throw "Invalid PowerShell syntax in $($collector.Name): $($details -join '; ')"
    }
}
. (Join-Path $PSScriptRoot '..\powershell\Workshop.Collection.ps1')
Add-Type @'
using System;
using System.Collections.Concurrent;
using System.Threading;
public static class WorkshopCollectionCounter {
    public static int Active, Maximum, Calls;
    public static ConcurrentDictionary<string,int> Attempts = new ConcurrentDictionary<string,int>();
    public static void Enter() {
        int active = Interlocked.Increment(ref Active);
        Interlocked.Increment(ref Calls);
        int old;
        do { old = Maximum; if (active <= old) break; }
        while (Interlocked.CompareExchange(ref Maximum, active, old) != old);
    }
    public static void Exit() { Interlocked.Decrement(ref Active); }
    public static void Reset() { Active = Maximum = Calls = 0; Attempts.Clear(); }
}
'@
Import-Module (Join-Path $PSScriptRoot 'CollectionFixture.psm1') -Force
function Assert-True { param([bool]$Condition, [string]$Message); if (-not $Condition) { throw $Message } }
$context = [PSCustomObject]@{ Name = 'test-context' }
$requests = @(1..12 | ForEach-Object { [PSCustomObject]@{ Kind = 'Graph'; Key = "query-$_"; Query = "query-$_" } })
$timer = [Diagnostics.Stopwatch]::StartNew()
$serial = Invoke-WorkshopCollectionBatch -Requests $requests -SubscriptionIds @('sub-a', 'sub-b') -DefaultProfile $context -ThrottleLimit 1
$serialMs = $timer.ElapsedMilliseconds
[WorkshopCollectionCounter]::Reset()
$timer.Restart()
$parallel = Invoke-WorkshopCollectionBatch -Requests ($requests + $requests[0]) -SubscriptionIds @('sub-a', 'sub-b') -DefaultProfile $context -ThrottleLimit 4
$parallelMs = $timer.ElapsedMilliseconds
$peakConcurrency = [WorkshopCollectionCounter]::Maximum
Assert-True ([WorkshopCollectionCounter]::Maximum -gt 1 -and [WorkshopCollectionCounter]::Maximum -le 4) 'Workers must overlap without exceeding the requested throttle.'
Assert-True ([WorkshopCollectionCounter]::Calls -eq 36) 'Pagination must retrieve all 3 pages and duplicate queries must run only once.'
foreach ($request in $requests) {
    Assert-True ($parallel[$request.Key].Rows.Count -eq 3) 'Every page must be retained.'
    Assert-True (($serial[$request.Key].Rows | ConvertTo-Json -Compress) -eq ($parallel[$request.Key].Rows | ConvertTo-Json -Compress)) 'Parallel and sequential rows must be identical and page-ordered.'
}
$graphBatch = $parallel
$collectorWrappers = @(
    ,@('Invoke-AzureDiscovery-CloudShell.ps1', 'Get-GraphRows')
    ,@('Invoke-AzureAdvisor-CloudShell.ps1', 'Run-Query')
    ,@('Invoke-AzureFinOps-CloudShell.ps1', 'Invoke-GraphQuery')
    ,@('Invoke-AzureGovernanceViz-CloudShell.ps1', 'Invoke-ARGQuery')
    ,@('Invoke-AzureSecurity-CloudShell.ps1', 'Invoke-AzureResourceGraphQuery')
    ,@('Invoke-AzureDiscovery.ps1', 'Invoke-ResourceGraphQuery')
)
function Invoke-SearchAzGraphWithRetry {
    param($Parameters)
    $Parameters.DefaultProfile = $context
    Search-AzGraph @Parameters
}
function Resolve-SubName { param($Id); return $Id }
function Export-Excel {
    param([Parameter(ValueFromPipeline)]$InputObject, $Path, $WorksheetName,
        [switch]$AutoSize, [switch]$AutoFilter, [switch]$FreezeTopRow, [switch]$BoldTopRow, $TableStyle)
    begin { $script:exportedRows = [System.Collections.Generic.List[object]]::new() }
    process { $script:exportedRows.Add($InputObject) }
}
$subscriptionIds = @('sub-a', 'sub-b')
$outputFile = 'offline-only.xlsx'
foreach ($wrapper in $collectorWrappers) {
    $path = Join-Path $PSScriptRoot "..\powershell\$($wrapper[0])"
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
    $functionName = $wrapper[1]
    $definition = $ast.Find({
        param($node)
        $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $functionName
    }, $true)
    . ([scriptblock]::Create($definition.Extent.Text))
    $arguments = @{ Query = 'query-1' }
    if ($functionName -in @('Run-Query', 'Invoke-GraphQuery')) { $arguments.Sheet = 'Fixture' }
    $observed = @(& $functionName @arguments)
    if ($arguments.Sheet) { $observed = $script:exportedRows.ToArray() }
    Assert-True (($observed | ConvertTo-Json -Compress) -eq ($parallel['query-1'].Rows | ConvertTo-Json -Compress)) "Cached wrapper $functionName changed data or page order."
}
$failures = @('forbidden', 'throttle', 'repeat' | ForEach-Object { [PSCustomObject]@{ Kind = 'Graph'; Key = $_; Query = $_ } })
$failureResults = Invoke-WorkshopCollectionBatch -Requests $failures -SubscriptionIds @('sub-a', 'sub-b') -DefaultProfile $context -ThrottleLimit 2 -MaxAttempts 2 -MaxDelay 0
Assert-True ($null -ne $failureResults['forbidden'].Error) 'Permission failures must remain visible.'
Assert-True ($failureResults['throttle'].Rows.Count -eq 3) 'A transient retry must not lose pages.'
Assert-True ($failureResults['repeat'].Error.ToString() -match 'repeated continuation') 'Repeated page tokens must fail explicitly.'
try { Get-WorkshopCachedRows $failureResults 'forbidden'; throw 'Cached failure was swallowed.' } catch {
    Assert-True ($_.ToString() -match '403') 'Consumers must receive the original cached failure.'
}
$rest = @(
    [PSCustomObject]@{ Kind = 'Rest'; Key = 'value'; Uri = 'https://management.azure.com/fixture/value'; Method = 'GET'; Headers = @{} }
    [PSCustomObject]@{ Kind = 'Rest'; Key = 'cost'; Uri = 'https://management.azure.com/fixture/cost'; Method = 'POST'; Headers = @{}; Body = '{"type":"ActualCost"}' }
)
$responses = Invoke-WorkshopCollectionBatch -Requests $rest -ThrottleLimit 2
Assert-True ($responses['value'].Response.value.Count -eq 2) 'REST nextLink pages must be fully retained.'
Assert-True ($responses['cost'].Response.properties.rows.Count -eq 2) 'Cost Management properties.nextLink pages must be fully retained.'
Assert-True ($responses['cost'].Response.properties.rows[1][0] -eq 20) 'Cost row arrays must not be flattened.'
$vaultRequests = @('allowed', 'denied' | ForEach-Object {
    [PSCustomObject]@{ Kind = 'Vault'; Key = $_; Now = [datetime]'2027-01-01'; Vault = [PSCustomObject]@{ name = $_; resourceGroup = 'rg'; subscriptionId = 'sub-a' } }
})
$vaultWarnings = @()
$vaults = Invoke-WorkshopCollectionBatch -Requests $vaultRequests -DefaultProfile $context -ThrottleLimit 2 -WarningVariable +vaultWarnings
Assert-True ($vaults['allowed'].Rows.Count -eq 2 -and $vaults['allowed'].Rows[0].DaysUntilExpiry -eq 9) 'Vault expiration rows must preserve item metadata and calculations.'
Assert-True ($vaults['denied'].Rows.Count -eq 1 -and $vaults['denied'].Rows[0].ItemType -eq 'Certificate') 'A denied secret list must not discard certificate data.'
Assert-True (($vaultWarnings -join ' ') -match 'Secret metadata access denied') 'Vault permission failures must remain visible.'

$originalThrottle = $env:AZWORKSHOP_COLLECTION_THROTTLE
$fixture = Join-Path ([IO.Path]::GetTempPath()) "workshop-queries-$([guid]::NewGuid()).ps1"
try {
    Set-Content -LiteralPath $fixture -Value @'
Run-Query -Query 'always'
$rows = Get-GraphRows -Query 'also always'
if ($false) { Run-Query -Query 'conditional' }
function NotCalled { Run-Query -Query 'function-local' }
try { Run-Query -Query 'optional' } catch { }
Run-Query -Query $dynamicQuery
'@
    $queries = @(Get-WorkshopLiteralQueries $fixture @('Run-Query', 'Get-GraphRows'))
    Assert-True (($queries -join ',') -eq 'always,also always') 'Prefetch must not evaluate dynamic, conditional or function-local queries.'
    $env:AZWORKSHOP_COLLECTION_THROTTLE = '0'
    $rejected = $false
    try { Get-WorkshopCollectionThrottle | Out-Null } catch { $rejected = $true }
    Assert-True $rejected 'Invalid concurrency must not silently change collection behavior.'
} finally {
    $env:AZWORKSHOP_COLLECTION_THROTTLE = $originalThrottle
    Remove-Item -LiteralPath $fixture -Force
}
Write-Host "Collection tests passed. Mock I/O: sequential ${serialMs}ms; parallel ${parallelMs}ms; speedup $([math]::Round($serialMs / $parallelMs, 2))x; max concurrency $peakConcurrency; all 36 pages preserved."

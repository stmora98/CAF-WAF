# Offline Az.Monitor-shaped commands, imported into the collector's real runspaces.
function Get-AzMetric {
    [CmdletBinding()]
    param(
        [string]$ResourceId, [string[]]$MetricName,
        [ValidateSet('Average', 'Maximum')][string]$AggregationType,
        [datetime]$StartTime, [datetime]$EndTime, [timespan]$TimeGrain,
        $DefaultProfile
    )
    if ($DefaultProfile.Marker -ne 'immutable-test-profile') { throw 'Missing explicit authentication context' }
    [MetricsTestState]::Enter()
    try {
        [MetricsTestState]::Calls.Enqueue([PSCustomObject]@{
            ResourceId = $ResourceId; Names = $MetricName; Aggregation = $AggregationType
            Start = $StartTime; End = $EndTime; Grain = $TimeGrain
            Profile = $DefaultProfile; Thread = [System.Threading.Thread]::CurrentThread.ManagedThreadId
        })
        [System.Threading.Thread]::Sleep(25)
        $key = "$ResourceId|$($MetricName -join ',')|$AggregationType"
        $attempt = [MetricsTestState]::Attempts.AddOrUpdate($key, 1, [Func[string,int,int]]{ param($k, $v) $v + 1 })
        if ($ResourceId -match 'denied') { throw 'HTTP 403 denied' }
        if ($ResourceId -match 'exhausted') { throw 'HTTP 503 service unavailable' }
        if ($ResourceId -match 'transient' -and $attempt -lt 3) { throw 'HTTP 429 throttled' }
        if ($MetricName.Count -gt 1 -and [MetricsTestState]::BatchMode -eq 'Fail') { throw 'Batch unsupported' }
        if ($ResourceId -match 'partial' -and $MetricName -contains 'CpuPercentage') { throw 'HTTP 400 metric unsupported' }
        # Reverse responses so callers must use metric identity, not response position.
        for ($i = $MetricName.Count - 1; $i -ge 0; $i--) {
            $name = $MetricName[$i]
            if ($MetricName.Count -gt 1 -and [MetricsTestState]::BatchMode -eq 'Omit' -and $i -eq 0) { continue }
            $empty = $ResourceId -match 'empty' -or ($ResourceId -match 'sql-fallback' -and $name -eq 'dtu_consumption_percent')
            $data = if ($empty) { @([PSCustomObject]@{ Average = $null; Maximum = $null }) } else {
                @(
                    [PSCustomObject]@{ Average = 0; Maximum = 2 }
                    [PSCustomObject]@{ Average = $null; Maximum = $null }
                    [PSCustomObject]@{ Average = 20.002; Maximum = 90 }
                )
            }
            [PSCustomObject]@{ Name = [PSCustomObject]@{ Value = $name }; Data = $data }
        }
    } finally { [MetricsTestState]::Exit() }
}

function Get-AzDiagnosticSetting {
    [CmdletBinding()]
    param([string]$ResourceId, $DefaultProfile)
    if ($DefaultProfile.Marker -ne 'immutable-test-profile') { throw 'Missing explicit authentication context' }
    [MetricsTestState]::Enter()
    try {
        [MetricsTestState]::Calls.Enqueue([PSCustomObject]@{ ResourceId = $ResourceId; Names = @('Diagnostics'); Profile = $DefaultProfile })
        [System.Threading.Thread]::Sleep(25)
        $attempt = [MetricsTestState]::Attempts.AddOrUpdate($ResourceId, 1, [Func[string,int,int]]{ param($k, $v) $v + 1 })
        if ($ResourceId -match 'denied') { throw 'HTTP 403 denied' }
        if ($ResourceId -match 'exhausted') { throw 'HTTP 503 service unavailable' }
        if ($ResourceId -match 'transient' -and $attempt -lt 3) { throw 'HTTP 429 throttled' }
        if ($ResourceId -match 'empty') { return }
        [PSCustomObject]@{ WorkspaceId = '/workspace'; StorageAccountId = '/storage'; EventHubAuthorizationRuleId = $null }
        [PSCustomObject]@{ WorkspaceId = $null; StorageAccountId = $null; EventHubAuthorizationRuleId = '/hub' }
    } finally { [MetricsTestState]::Exit() }
}

function Start-Sleep {
    param([int]$Seconds)
    [MetricsTestState]::Sleeps.Enqueue($Seconds)
}

Export-ModuleMember -Function Get-AzMetric, Get-AzDiagnosticSetting, Start-Sleep

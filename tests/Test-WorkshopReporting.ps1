$ErrorActionPreference = 'Stop'
Import-Module ImportExcel -ErrorAction Stop
. (Join-Path $PSScriptRoot '..\powershell\Workshop.Reporting.ps1')

function Assert-True {
    param([bool]$Condition, [string]$Message)
    if (-not $Condition) { throw $Message }
}

$temp = Join-Path ([IO.Path]::GetTempPath()) "workshop-reporting-$([guid]::NewGuid())"
New-Item -ItemType Directory -Path $temp | Out-Null
try {
    $workbook = Join-Path $temp 'AzureSecurity_test.xlsx'
    @(
        [PSCustomObject]@{ Source = 'Defender'; Status = 'Available'; Details = ''; RequiredAccess = '' }
        [PSCustomObject]@{ Source = 'Graph'; Status = 'Forbidden'; Details = 'HTTP 403'; RequiredAccess = 'Security Reader' }
        [PSCustomObject]@{ Source = 'Endpoint'; Status = 'NoData'; Details = 'No devices'; RequiredAccess = '' }
        [PSCustomObject]@{ Source = 'Identity'; Status = 'Skipped'; Details = 'By parameter'; RequiredAccess = '' }
    ) | Export-Excel -Path $workbook -WorksheetName SourceStatus
    [PSCustomObject]@{ Result = 'No resources found' } | Export-Excel -Path $workbook -WorksheetName VMs
    [PSCustomObject]@{ Service = 'SQL'; Error = 'Bad query' } | Export-Excel -Path $workbook -WorksheetName QueryErrors
    $result = New-WorkshopPhaseResult 'Security'
    Read-WorkshopWorkbookDiagnostics $result $workbook
    Assert-True ($result.Status -eq 'Partial') 'Unavailable sources must make a phase partial.'
    Assert-True (@($result.Issues | Where-Object Kind -eq MissingData).Count -eq 2) 'Expected Graph access failure and checklist error.'
    Assert-True (@($result.Issues | Where-Object Kind -eq NoData).Count -eq 2) 'Empty collections must remain distinct from errors.'
    Assert-True (@($result.Issues | Where-Object Kind -eq Skipped).Count -eq 1) 'Skipped source must be reported.'
    Assert-True (($result.Issues.Details -join ' ') -match 'Security Reader') 'Required permission must appear in summary.'

    $script = Join-Path $temp 'phase.ps1'
    Set-Content -LiteralPath $script -Value @'
Write-Warning 'Metric denied for vm-1'
Write-Error 'Nonterminating query error' -ErrorAction Continue
Write-Host '  ! Actual cost unavailable for subscription Test'
[PSCustomObject]@{ Name = 'vm-1'; Assessment = 'No data' } |
    Export-Excel -Path (Join-Path $env:WORKSHOP_TEST_OUTPUT 'AzureMetrics_test.xlsx') -WorksheetName Metrics
'@
    $env:WORKSHOP_TEST_OUTPUT = $temp
    $phase = Invoke-PhaseWithValidation -Name Metrics -ScriptPath $script -OutputFolder $temp -WorkbookPattern 'AzureMetrics_*.xlsx' -MaxAttempts 1
    Assert-True ($phase.Status -eq 'Partial') 'Captured streams must make phase partial.'
    Assert-True (@($phase.Issues | Where-Object Kind -eq Error).Count -eq 1) 'Nonterminating errors must survive stream redirection.'
    Assert-True (@($phase.Issues | Where-Object Kind -eq Warning).Count -eq 2) 'Warnings and existing host diagnostics must survive.'
    Assert-True (($phase.Issues.Details -join ' ') -match 'vm-1') 'Missing metric resource identity must be preserved.'
    Assert-True (@($phase.Issues | Where-Object Kind -eq NoData).Count -eq 1) 'Metrics Assessment=No data must appear in summary.'

    $healthyWorkbook = Join-Path $temp 'healthy.xlsx'
    [PSCustomObject]@{ Name = 'vm-healthy'; Assessment = 'Right-sized' } | Export-Excel -Path $healthyWorkbook -WorksheetName Metrics
    $healthy = New-WorkshopPhaseResult 'Healthy'
    Read-WorkshopWorkbookDiagnostics $healthy $healthyWorkbook
    Assert-True ($healthy.Status -eq 'Completed' -and $healthy.Issues.Count -eq 0) 'Healthy rows must not produce false warnings.'

    $empty = New-WorkshopPhaseResult 'Empty'
    [PSCustomObject]@{ Result = 'No data found' } | Export-Excel -Path (Join-Path $temp 'empty.xlsx') -WorksheetName Resources
    Read-WorkshopWorkbookDiagnostics $empty (Join-Path $temp 'empty.xlsx')
    Assert-True ($empty.Status -eq 'Completed' -and $empty.Issues[0].Kind -eq 'NoData') 'A successfully queried empty dataset is not a failed assessment.'

    $retryScript = Join-Path $temp 'retry.ps1'
    Set-Content -LiteralPath $retryScript -Value @'
$marker = Join-Path $env:WORKSHOP_TEST_OUTPUT 'retried.txt'
if (-not (Test-Path -LiteralPath $marker)) {
    Set-Content -LiteralPath $marker -Value 'first attempt'
    throw 'Transient export failure'
}
[PSCustomObject]@{ Name = 'recovered' } |
    Export-Excel -Path (Join-Path $env:WORKSHOP_TEST_OUTPUT 'AzureRetry_test.xlsx') -WorksheetName Data
'@
    function Start-Sleep { param($Seconds) }
    $recovered = Invoke-PhaseWithValidation -Name Retry -ScriptPath $retryScript -OutputFolder $temp -WorkbookPattern 'AzureRetry_*.xlsx' -MaxAttempts 2
    Assert-True ($recovered.Status -eq 'Partial' -and $recovered.Workbooks.Count -eq 1) 'Recovered attempts must retain warnings but accept the new workbook.'
    Assert-True (($recovered.Issues.Details -join ' ') -match 'Transient export failure') 'Recovered error history must not disappear.'

    Set-Content -LiteralPath $script -Value "throw 'Phase exploded'"
    $missing = Invoke-PhaseWithValidation -Name FinOps -ScriptPath $script -OutputFolder $temp -WorkbookPattern 'AzureFinOps_*.xlsx' -MaxAttempts 1
    Assert-True ($missing.Status -eq 'Failed') 'FinOps must not reuse an Advisor or other workbook.'
    Assert-True (($missing.Issues.Details -join ' ') -match 'Phase exploded') 'Terminating error must be preserved.'

    Set-Content -LiteralPath $script -Value "Write-Host 'No new workbook'"
    $stale = Invoke-PhaseWithValidation -Name Metrics -ScriptPath $script -OutputFolder $temp -WorkbookPattern 'AzureMetrics_*.xlsx' -MaxAttempts 1
    Assert-True ($stale.Status -eq 'Failed') 'An unchanged workbook from an earlier attempt must not count as successful output.'

    Set-Content -LiteralPath (Join-Path $temp 'AzureBroken_test.xlsx') -Value 'Not a ZIP'
    $invalid = New-WorkshopPhaseResult 'Broken'
    Read-WorkshopWorkbookDiagnostics $invalid (Join-Path $temp 'AzureBroken_test.xlsx')
    Assert-True ($invalid.Status -eq 'Failed') 'Corrupt workbook must fail validation.'

    Write-WorkshopSummary -Results @($result, $phase, $missing, $stale, $invalid) -OutputDir $temp -StartTime (Get-Date) -Subscriptions @([PSCustomObject]@{ Name = 'Test'; Id = 'test-id' })
    $saved = Get-Content -LiteralPath (Join-Path $temp 'AssessmentSummary.json') -Raw | ConvertFrom-Json
    Assert-True ($saved.Status -eq 'Failed') 'Saved summary must not claim success after phase failures.'
    Assert-True ($saved.Phases.Count -eq 5) 'All phase results must persist.'
    Assert-True (($saved.Phases.Issues.Details -join ' ') -match 'HTTP 403') 'Saved summary must include source error reasons.'

    $launcherPath = Join-Path $PSScriptRoot '..\powershell\Launch-AzureWorkshop.ps1'
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($launcherPath, [ref]$null, [ref]$null)
    $auth = $ast.Find({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Connect-AzAccountWithWamFallback' }, $true)
    . ([scriptblock]::Create($auth.Extent.Text))
    $script:events = [System.Collections.Generic.List[string]]::new()
    function Update-AzConfig {
        param($LoginExperienceV2, $Scope, $EnableLoginByWam, $ErrorAction)
        if ($LoginExperienceV2) { $script:events.Add("Config:$LoginExperienceV2/$Scope") }
    }
    function Disconnect-AzAccount { param($ErrorAction) }
    function Connect-AzAccount { param([switch]$SkipContextPopulation, [switch]$UseDeviceAuthentication, $ErrorAction); $script:events.Add('Connect') }
    Connect-AzAccountWithWamFallback -ForceAccountSelection
    Assert-True ($script:events[0] -eq 'Config:Off/Process') 'Login subscription prompt must be disabled before sign-in, without changing user configuration.'
    Assert-True ($script:events[1] -eq 'Connect') 'Authentication must still run.'
    $selector = $ast.Find({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Select-WorkshopSubscriptions' }, $true)
    . ([scriptblock]::Create($selector.Extent.Text))
    $subscriptions = @([PSCustomObject]@{ Id = 'a' }, [PSCustomObject]@{ Id = 'b' }, [PSCustomObject]@{ Id = 'c' })
    $selected = @(Select-WorkshopSubscriptions -AllSubscriptions $subscriptions -RequestedIds 'a,c')
    Assert-True (($selected.Id -join ',') -eq 'a,c') 'Explicit multi-subscription selection must remain unchanged.'

    $metricsAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot '..\powershell\Invoke-AzureMetrics-CloudShell.ps1'), [ref]$null, [ref]$null)
    foreach ($name in @('Test-TransientAzureError', 'Get-AvgMetric', 'Get-MaxMetric')) {
        $definition = $metricsAst.Find({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name }, $true)
        . ([scriptblock]::Create($definition.Extent.Text))
    }
    function Get-AzMetric { throw 'Metric access denied' }
    $metricErrors = @(Get-AvgMetric -ResourceId '/resources/vm-1' -MetricName 'CPU' 3>&1 | Where-Object { $_ -is [System.Management.Automation.WarningRecord] })
    Assert-True ($metricErrors.Count -eq 1 -and $metricErrors[0] -is [System.Management.Automation.WarningRecord]) 'Metric errors must no longer silently return null.'
    Assert-True ($metricErrors[0].Message -match 'CPU.*vm-1.*Metric access denied') 'Metric diagnostic must include the metric, resource and underlying error.'
    function Get-AzMetric { [PSCustomObject]@{ Data = @() } }
    $metricEmpty = @(Get-MaxMetric -ResourceId '/resources/vm-1' -MetricName 'CPU' 3>&1 | Where-Object { $_ -is [System.Management.Automation.WarningRecord] })
    Assert-True ($metricEmpty.Count -eq 1 -and $metricEmpty[0].Message -match 'no samples') 'Missing metric samples must be visible.'

    foreach ($scenario in @('Completed', 'Failed', 'Interrupted')) {
        $fixture = Join-Path $temp $scenario
        & (Get-Process -Id $PID).Path -NoProfile -File (Join-Path $PSScriptRoot 'Invoke-WorkshopLauncherFixture.ps1') -FixtureRoot $fixture -Scenario $scenario
        $expectedExit = if ($scenario -eq 'Completed') { 0 } else { 1 }
        Assert-True ($LASTEXITCODE -eq $expectedExit) "Unexpected launcher exit code for $scenario."
        $summary = Get-Content -LiteralPath (Join-Path $fixture 'output\AssessmentSummary.json') -Raw | ConvertFrom-Json
        Assert-True ($summary.Status -eq $(if ($scenario -eq 'Completed') { 'Completed' } else { 'Failed' })) "Wrong persisted launcher status for $scenario."
        if ($scenario -eq 'Completed') {
            Assert-True (($summary.Phases | Where-Object Phase -eq 'FinOps').Status -eq 'Skipped') 'Explicit skip must persist.'
        } elseif ($scenario -eq 'Failed') {
            Assert-True (($summary.Phases | Where-Object Phase -eq 'Security').Status -eq 'Failed') 'Failed security must be reported.'
            Assert-True (($summary.Phases | Where-Object Phase -eq 'Checklists').Status -eq 'Completed') 'Later phases must continue after a collection failure.'
            Assert-True (Test-Path -LiteralPath (Join-Path $fixture 'output\07_Dashboard\WAF_Dashboard.html')) 'Partial dashboard should still be produced.'
        } else {
            Assert-True (($summary.Phases | Where-Object Phase -eq 'Dashboard').Status -eq 'NotRun') 'Interrupted run must identify phases not reached.'
        }
    }
    Write-Host 'All workshop reporting and authentication tests passed.'
} finally {
    Remove-Item Env:\WORKSHOP_TEST_OUTPUT -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $temp -Recurse -Force
}

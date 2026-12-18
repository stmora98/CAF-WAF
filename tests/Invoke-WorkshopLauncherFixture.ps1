param([string]$FixtureRoot, [ValidateSet('Completed', 'Failed', 'Interrupted')][string]$Scenario)

$ErrorActionPreference = 'Stop'
Import-Module ImportExcel
$scriptDir = Join-Path $FixtureRoot 'scripts'
$OutputDir = Join-Path $FixtureRoot 'output'
$repoRoot = $FixtureRoot
New-Item -ItemType Directory -Path $scriptDir, $OutputDir -Force | Out-Null
Copy-Item -LiteralPath (Join-Path $PSScriptRoot '..\powershell\Workshop.Reporting.ps1') -Destination $scriptDir
foreach ($folder in @('01_Discovery', '02_Advisor', '03_Metrics', '04_Governance', '05_Security', '06_Checklists', '07_Dashboard')) {
    if ($Scenario -eq 'Interrupted' -and $folder -eq '03_Metrics') { continue }
    New-Item -ItemType Directory -Path (Join-Path $OutputDir $folder) | Out-Null
}
foreach ($phase in @('Discovery', 'Advisor', 'FinOps', 'Metrics', 'GovernanceViz', 'Security', 'Checklists')) {
    $fileName = if ($phase -eq 'GovernanceViz') { 'AzureGovernance.xlsx' } else { "Azure${phase}_test.xlsx" }
    $code = "[PSCustomObject]@{ Name = 'test-resource' } | Export-Excel -Path (Join-Path `$env:AZWORKSHOP_OUTPUT '$fileName') -WorksheetName Resources"
    if ($phase -eq 'Security' -and $Scenario -eq 'Failed') { $code = "throw 'Fixture security access failure'" }
    Set-Content -LiteralPath (Join-Path $scriptDir "Invoke-Azure$phase-CloudShell.ps1") -Value $code
}
function Start-Sleep { param($Seconds) }
function Invoke-FixtureDashboard {
    param($ScriptPath, $Directory)
    Set-Content -LiteralPath (Join-Path $Directory '07_Dashboard\WAF_Dashboard.html') -Value '<html>fixture</html>'
    $global:LASTEXITCODE = 0
}
$pythonCmd = 'Invoke-FixtureDashboard'
$pythonArgs = @()
$SkipFinOps = $Scenario -eq 'Completed'
$SkipMetrics = $false
$SkipGraphSecurity = $false
$assessmentSubscriptions = @([PSCustomObject]@{ Name = 'Test'; Id = 'test-id' })

$launcher = Get-Content -LiteralPath (Join-Path $PSScriptRoot '..\powershell\Launch-AzureWorkshop.ps1') -Raw
$ast = [System.Management.Automation.Language.Parser]::ParseInput($launcher, [ref]$null, [ref]$null)
$start = $ast.Find({
    param($node)
    $node -is [System.Management.Automation.Language.AssignmentStatementAst] -and $node.Left.Extent.Text -eq '$startTime'
}, $true)
if (-not $start) { throw 'Could not locate launcher assessment entry point.' }
. ([scriptblock]::Create($launcher.Substring($start.Extent.StartOffset)))

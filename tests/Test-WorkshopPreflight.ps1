param([switch]$Gui)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\powershell\Workshop.Preflight.ps1')

function Assert-True {
    param([bool]$Condition, [string]$Message)
    if (-not $Condition) { throw $Message }
}

$ok = New-WorkshopCheck 'Runtime' 'OK' $true 'Supported' ''
$missing = New-WorkshopCheck 'Runtime' 'Missing' $true 'Unsupported' 'Upgrade'
$warning = New-WorkshopCheck 'Optional role' 'Warning' $false 'Not confirmed' 'Activate PIM'
Assert-True (Test-WorkshopChecks @($ok, $warning)) 'Optional warnings must not block.'
Assert-True (-not (Test-WorkshopChecks @($missing))) 'Missing runtimes must block.'
Assert-True (-not (Test-WorkshopChecks @((New-WorkshopCheck 'Reader' 'Unknown' $true 'HTTP 429' 'Retry')))) 'Unverified required access must block.'
$blocked = $false
try { Show-WorkshopPreflight -Title 'Offline test' -NonInteractive -GetChecks { $missing } }
catch { $blocked = $_.Exception.Message -like '*Required prerequisites*' }
Assert-True $blocked 'Noninteractive mode must not bypass failed checks.'
Show-WorkshopPreflight -Title 'Offline test' -NonInteractive -GetChecks { $ok; $warning }

$permission = [pscustomobject]@{ actions = @('*/read'); notActions = @('Microsoft.Authorization/*') }
Assert-True (Test-WorkshopPermission @($permission) 'Microsoft.Resources/subscriptions/read') 'Wildcard Reader permission must work.'
Assert-True (-not (Test-WorkshopPermission @($permission) 'Microsoft.Authorization/roleAssignments/read')) 'NotActions must exclude a grant.'
Assert-True (Test-WorkshopPermission @($permission, [pscustomobject]@{ actions = @('*'); notActions = @() }) 'Microsoft.Authorization/roleAssignments/read') 'Separate grants must remain additive.'

function Get-Module { param($Name, [switch]$ListAvailable) [pscustomobject]@{ Version = [version]'1.0' } }
function Import-Module { param($Name) }
function Invoke-TestPython {
    if ($args -contains 'import openpyxl') { $global:LASTEXITCODE = 1 }
    else { '3.13.0'; $global:LASTEXITCODE = 0 }
}
$local = @(Get-WorkshopLocalChecks -Python $null -RequiredModules @('Az.Accounts'))
Assert-True (@($local | Where-Object { $_.Name -eq 'Python >= 3.9' -and $_.Status -eq 'Missing' }).Count -eq 1) 'No Python must be reported, not skipped.'
$local = @(Get-WorkshopLocalChecks -Python @{ Cmd = 'Invoke-TestPython'; Args = @() } -RequiredModules @('Az.Accounts'))
Assert-True (Test-WorkshopChecks $local) 'Installable openpyxl must not block initial confirmation.'
Assert-True (@($local | Where-Object { $_.Name -eq 'Python openpyxl' -and $_.Required -and $_.Status -eq 'Install' }).Count -eq 1) 'Missing required openpyxl must be marked for installation.'
$originalVersion = $PSVersionTable.PSVersion
try {
    $PSVersionTable.PSVersion = [version]'5.1'
    $local = @(Get-WorkshopLocalChecks -Python $null)
    Assert-True (@($local | Where-Object { $_.Name -eq 'PowerShell >= 7.0' -and $_.Status -eq 'Missing' }).Count -eq 1) 'Windows PowerShell must show an unsupported runtime.'
} finally { $PSVersionTable.PSVersion = $originalVersion }

$script:mode = 'Reader'
$script:graphRequests = @()
$script:authRequests = 0
$script:permissionRequests = 0
function Invoke-AzRestMethod {
    param($Method, $Path, $Uri)
    $script:permissionRequests++
    if ($script:mode -eq 'Network') { throw 'HTTP 429 - retry later' }
    if ($script:mode -eq 'Denied') {
        return [pscustomobject]@{ StatusCode = 200; Content = '{"value":[{"actions":["*/read"],"notActions":["Microsoft.Authorization/*"]}]}' }
    }
    if ($script:mode -eq 'Paged' -and -not $Uri) {
        return [pscustomobject]@{ StatusCode = 200; Content = '{"value":[],"nextLink":"https://management.azure.com/next"}' }
    }
    [pscustomobject]@{ StatusCode = 200; Content = '{"value":[{"actions":["*/read"],"notActions":[]}]}' }
}
function Get-AzAccessToken {
    $claims = '{"wids":["5d6b6bb7-de71-4623-b4af-96380a352509","88d8e3e3-8f55-4a1e-953a-9b9898b8876b"]}'
    if ($script:mode -eq 'NoRole') { $claims = '{"wids":[]}' }
    if ($script:mode -eq 'NoClaims') { $claims = '{}' }
    if ($script:mode -eq 'TokenFailed') { throw 'Token acquisition failed' }
    $encoded = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($claims)).TrimEnd('=').Replace('+', '-').Replace('/', '_')
    [pscustomobject]@{ Token = (ConvertTo-SecureString "header.$encoded.signature" -AsPlainText -Force) }
}
function Get-AzContext { [pscustomobject]@{ Account = [pscustomobject]@{ Id = 'test@example.invalid' } } }
function Get-MgContext {
    [pscustomobject]@{
        TenantId = $(if ($script:mode -eq 'WrongTenant') { 'other-tenant' } else { 'test-tenant' })
        Account = 'test@example.invalid'
        Scopes = @('Application.Read.All', 'User.Read.All', 'SecurityIncident.Read.All', 'SecurityAlert.Read.All')
    }
}
function Connect-MgGraph { $script:authRequests++ }
function Disconnect-MgGraph { }
function Invoke-MgGraphRequest {
    param($Method, $Uri)
    $script:graphRequests += $Uri
    if ($script:mode -eq 'GraphDenied') { throw 'HTTP 403 - insufficient privileges' }
    @{ value = @() }
}

$subscriptions = @([pscustomobject]@{ Name = 'Fixture'; Id = 'test-subscription' })
$access = @(Get-WorkshopAccessChecks -Subscriptions $subscriptions -TenantId 'test-tenant')
Assert-True (Test-WorkshopChecks $access) 'Reader access and empty Graph collections must pass.'
Assert-True ($script:graphRequests.Count -eq 4) 'Each enabled Graph source needs an independent read-only probe.'
$roleRows = @($access | Where-Object Name -like 'Entra role:*')
Assert-True ($roleRows.Count -eq 8) 'Every supported Entra role must have its own named row.'
Assert-True (@($roleRows | Where-Object { $_.Status -eq 'OK' }).Count -eq 2) 'Secure token role claims must be recognized individually.'
Assert-True (@($roleRows | Where-Object { $_.Name -eq 'Entra role: Security Reader' -and $_.Details -like 'YES*' }).Count -eq 1) 'Security Reader must show YES when active.'
Assert-True (@($roleRows | Where-Object { $_.Name -eq 'Entra role: Directory Readers' -and $_.Details -like 'YES*' }).Count -eq 1) 'Directory Readers must show YES when active.'
Assert-True (@($roleRows | Where-Object { $_.Name -eq 'Entra role: Global Reader' -and $_.Details -like 'NO*' -and $_.Status -eq 'Warning' }).Count -eq 1) 'Shared alternative Global Reader must appear once and show NO when not confirmed.'
Assert-True (@($access | Where-Object { $_.Name -like 'Cost Management*' -and $_.Status -eq 'OK' }).Count -eq 1) 'Reader wildcard includes CostManagement/query/read.'
$script:mode = 'Denied'
$access = @(Get-WorkshopAccessChecks -Subscriptions $subscriptions -TenantId 'test-tenant' -SkipGraphSecurity)
Assert-True (-not (Test-WorkshopChecks $access)) 'Excluded core permissions must block.'
$script:mode = 'Network'
$access = @(Get-WorkshopAccessChecks -Subscriptions $subscriptions -TenantId 'test-tenant' -SkipGraphSecurity)
Assert-True (@($access | Where-Object { $_.Required -and $_.Status -eq 'Unknown' }).Count -eq 1) 'API failures must not be misreported as missing roles.'
$script:mode = 'Paged'
$script:permissionRequests = 0
$access = @(Get-WorkshopAccessChecks -Subscriptions $subscriptions -TenantId 'test-tenant' -SkipGraphSecurity -SkipFinOps)
Assert-True (Test-WorkshopChecks $access) 'Permissions on subsequent pages must be recognized.'
Assert-True ($script:permissionRequests -eq 2) 'Permission pagination must be followed.'
Assert-True (@($access | Where-Object Name -like 'Cost Management*').Count -eq 0) 'Skipped FinOps must not produce cost checks.'
$script:graphRequests = @()
$script:authRequests = 0
$null = @(Get-WorkshopAccessChecks -Subscriptions $subscriptions -TenantId 'test-tenant' -SkipGraphSecurity)
Assert-True ($script:graphRequests.Count -eq 0 -and $script:authRequests -eq 0) 'SkipGraphSecurity must avoid all Graph authentication and probes.'
$script:mode = 'GraphDenied'
$access = @(Get-WorkshopAccessChecks -Subscriptions $subscriptions -TenantId 'test-tenant')
Assert-True (Test-WorkshopChecks $access) 'Optional Graph access failures must not block Azure assessment.'
Assert-True (@($access | Where-Object { $_.Name -like 'Graph *' -and $_.Status -eq 'Warning' }).Count -eq 4) 'Graph access failures must identify each unavailable source.'
$script:mode = 'NoRole'
$access = @(Get-WorkshopAccessChecks -Subscriptions $subscriptions -TenantId 'test-tenant')
Assert-True (Test-WorkshopChecks $access) 'Missing role claims must not override successful API access.'
Assert-True (@($access | Where-Object { $_.Name -like 'Entra role:*' -and $_.Status -eq 'Warning' -and $_.Details -like 'NO*' }).Count -eq 8) 'Empty active-role claims must show each unconfirmed role without blocking.'
foreach ($mode in @('NoClaims', 'TokenFailed')) {
    $script:mode = $mode
    $access = @(Get-WorkshopAccessChecks -Subscriptions $subscriptions -TenantId 'test-tenant')
    Assert-True (@($access | Where-Object { $_.Name -like 'Entra role:*' -and $_.Status -eq 'Unknown' -and $_.Details -like 'UNKNOWN*' }).Count -eq 8) 'Missing claims or token failures must show UNKNOWN for every named role, never NO.'
    Assert-True (Test-WorkshopChecks $access) 'Unverifiable optional roles must not block required Azure checks.'
}
$script:mode = 'WrongTenant'
$script:graphRequests = @()
$access = @(Get-WorkshopAccessChecks -Subscriptions $subscriptions -TenantId 'test-tenant')
Assert-True ($script:graphRequests.Count -eq 0) 'Graph must never probe the wrong tenant.'
Assert-True (@($access | Where-Object { $_.Name -eq 'Microsoft Graph permissions' -and $_.Status -eq 'Unknown' }).Count -eq 1) 'Graph account mismatch must be explicit.'

# Run the launcher's actual startup path with a failing gate; no login or output writes.
$launcher = Join-Path $PSScriptRoot '..\powershell\Launch-AzureWorkshop.ps1'
$fixture = Join-Path ([IO.Path]::GetTempPath()) "workshop-preflight-$([guid]::NewGuid())"
New-Item -ItemType Directory -Path $fixture | Out-Null
$sentinel = Join-Path $fixture 'previous-output.txt'
Set-Content -LiteralPath $sentinel -Value 'preserve'
$job = $null
try {
    $job = Start-Job -ArgumentList $launcher, $fixture -ScriptBlock {
        param($Launcher, $Output)
        function Show-WorkshopPreflight { throw 'Fixture gate blocked before assessment' }
        function Connect-AzAccount { throw 'Authentication must not run before local checks' }
        $code = [IO.File]::ReadAllText($Launcher).Replace(
            ". (Join-Path `$scriptDir 'Workshop.Preflight.ps1')",
            '# Fixture supplies the prerequisite screen.')
        & ([scriptblock]::Create($code)) -OutputDir $Output -NonInteractive
    }
    $null = Wait-Job $job -Timeout 30
    Assert-True ($job.State -eq 'Failed') 'Blocked gate must stop the real launcher.'
    $errors = @()
    $null = Receive-Job $job -ErrorAction SilentlyContinue -ErrorVariable errors
    Assert-True (($errors -join ' ') -match 'Fixture gate blocked') 'Expected startup gate must be the failure.'
    Assert-True ((Get-Content -LiteralPath $sentinel) -eq 'preserve') 'Failed checks must preserve previous output.'
} finally {
    if ($job) { Stop-Job $job; Remove-Job $job }
    Remove-Item -LiteralPath $sentinel -Force
    Remove-Item -LiteralPath $fixture -Force
}

if ($Gui) {
    Add-Type -AssemblyName System.Windows.Forms, System.Drawing
    $script:uiFailure = $null
    $script:refreshed = $false
    $timer = [System.Windows.Forms.Timer]::new()
    $timer.Interval = 200
    $timer.add_Tick({
        $form = @([System.Windows.Forms.Application]::OpenForms | Where-Object Text -eq 'Workshop preflight UI test')[0]
        if (-not $form) { return }
        try {
            $layout = $form.Controls[0]
            $grid = $layout.Controls | Where-Object { $_ -is [System.Windows.Forms.DataGridView] }
            $buttons = $layout.Controls | Where-Object { $_ -is [System.Windows.Forms.FlowLayoutPanel] }
            $continue = $buttons.Controls | Where-Object Text -eq 'Continue'
            if (-not $script:refreshed) {
                Assert-True (-not $continue.Enabled) 'Continue must be disabled for missing requirements.'
                Assert-True ($grid.Rows[0].Cells[0].Value -eq 'Missing') 'Missing status must be visible.'
                $script:refreshed = $true
                ($buttons.Controls | Where-Object Text -eq 'Recheck').PerformClick()
            } else {
                Assert-True $continue.Enabled 'Recheck must enable Continue after requirements pass.'
                Assert-True ($grid.Rows.Count -eq 2) 'Recheck must render all updated checks.'
                $timer.Stop()
                $continue.PerformClick()
            }
        } catch {
            $script:uiFailure = $_
            $timer.Stop()
            $form.Close()
        }
    })
    $timer.Start()
    try {
        Show-WorkshopPreflight -Title 'Workshop preflight UI test' -GetChecks {
            if ($script:refreshed) { $ok; $warning } else { $missing }
        }
    } finally { $timer.Stop(); $timer.Dispose() }
    if ($script:uiFailure) { throw $script:uiFailure }
}
Write-Host 'Workshop prerequisite tests passed.' -ForegroundColor Green

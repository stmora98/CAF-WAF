param([switch]$ShowMissingPowerShell)

function Resolve-PythonCommand {
    foreach ($candidate in @(
        @{ Cmd = "py"; Args = @("-3") },
        @{ Cmd = "python3"; Args = @() },
        @{ Cmd = "python"; Args = @() }
    )) {
        if (-not (Get-Command $candidate.Cmd -ErrorAction SilentlyContinue)) { continue }
        try {
            $out = & $candidate.Cmd @($candidate.Args) -c "import sys; sys.exit(0 if sys.version_info >= (3, 9) else 1)" 2>&1
            if ($LASTEXITCODE -eq 0) { return $candidate }
        } catch {
            Write-Verbose "Python probe failed for $($candidate.Cmd): $($_.Exception.Message)"
        }
    }
    return $null
}

function New-WorkshopCheck {
    param(
        [string]$Name,
        [ValidateSet('OK', 'Install', 'Warning', 'Missing', 'Unknown', 'Skipped')][string]$Status,
        [bool]$Required,
        [string]$Details,
        [string]$Remediation
    )
    [pscustomobject]@{
        Name = $Name; Status = $Status; Required = $Required
        Details = $Details; Remediation = $Remediation
    }
}

function Test-WorkshopChecks {
    param([object[]]$Checks)
    return @($Checks | Where-Object { $_.Required -and $_.Status -notin @('OK', 'Install') }).Count -eq 0
}

function Get-WorkshopLocalChecks {
    param($Python, [string[]]$RequiredModules)

    $supported = $PSVersionTable.PSVersion -ge [version]'7.0'
    New-WorkshopCheck 'PowerShell >= 7.0' $(if ($supported) { 'OK' } else { 'Missing' }) $true `
        "Detected: $($PSVersionTable.PSVersion)" 'Install PowerShell 7: https://aka.ms/powershell'
    if ($Python) {
        $version = & $Python.Cmd @($Python.Args) -c 'import sys, platform; print(platform.python_version()); sys.exit(0 if sys.version_info >= (3, 9) else 1)' 2>&1
        $valid = $LASTEXITCODE -eq 0
        New-WorkshopCheck 'Python >= 3.9' $(if ($valid) { 'OK' } else { 'Missing' }) $true `
            "Detected: $version ($($Python.Cmd) $($Python.Args -join ' '))" 'Install Python 3.9 or later: https://www.python.org/downloads/'
        & $Python.Cmd @($Python.Args) -c 'import openpyxl' 2>$null
        $installed = $LASTEXITCODE -eq 0
        New-WorkshopCheck 'Python openpyxl' $(if ($installed) { 'OK' } else { 'Install' }) $true `
            $(if ($installed) { 'Import succeeded.' } else { 'Missing; the launcher will install it before assessment.' }) `
            'Install with the selected interpreter: python -m pip install openpyxl'
    } else {
        New-WorkshopCheck 'Python >= 3.9' 'Missing' $true 'No executable Python 3.9+ found (py -3, python3, python).' `
            'Install Python 3.9 or later, enable PATH, and reopen the launcher: https://www.python.org/downloads/'
    }
    foreach ($name in $RequiredModules) {
        $module = Get-Module -ListAvailable -Name $name | Sort-Object Version -Descending | Select-Object -First 1
        New-WorkshopCheck $name $(if ($module) { 'OK' } else { 'Install' }) $true `
            $(if ($module) { "Installed: $($module.Version)" } else { 'Missing; automatic installation for CurrentUser follows confirmation.' }) `
            "Install-Module $name -Scope CurrentUser"
    }
    New-WorkshopCheck 'Azure / Entra permissions' 'Warning' $false `
        'Pending sign-in. Account roles and subscription access cannot be checked offline.' `
        'Continue to sign in and choose subscriptions. A second verification screen appears before assessment.'
}

function Test-WorkshopPermission {
    param([object[]]$Permissions, [string]$Action)
    foreach ($permission in $Permissions) {
        $allowed = @($permission.actions | Where-Object { $Action -like $_ }).Count -gt 0
        $excluded = @($permission.notActions | Where-Object { $Action -like $_ }).Count -gt 0
        if ($allowed -and -not $excluded) { return $true }
    }
    return $false
}

function Get-WorkshopAccessChecks {
    param([object[]]$Subscriptions, [string]$TenantId, [switch]$SkipGraphSecurity, [switch]$SkipFinOps)

    foreach ($subscription in $Subscriptions) {
        $name = "$($subscription.Name) ($($subscription.Id))"
        try {
            $response = Invoke-AzRestMethod -Method GET -Path "/subscriptions/$($subscription.Id)/providers/Microsoft.Authorization/permissions?api-version=2022-04-01" -ErrorAction Stop
            if ([int]$response.StatusCode -ne 200) { throw "Permissions API returned HTTP $($response.StatusCode)." }
            $body = $response.Content | ConvertFrom-Json -ErrorAction Stop
            $permissions = @($body.value)
            while ($body.nextLink) {
                $response = Invoke-AzRestMethod -Method GET -Uri $body.nextLink -ErrorAction Stop
                if ([int]$response.StatusCode -ne 200) { throw "Permissions API returned HTTP $($response.StatusCode)." }
                $body = $response.Content | ConvertFrom-Json -ErrorAction Stop
                $permissions += @($body.value)
            }
            $requiredActions = @(
                'Microsoft.Resources/subscriptions/resourceGroups/read',
                'Microsoft.Authorization/roleAssignments/read',
                'Microsoft.Authorization/policyAssignments/read',
                'Microsoft.Resources/subscriptions/read'
            )
            $missing = @($requiredActions | Where-Object { -not (Test-WorkshopPermission $permissions $_) })
            New-WorkshopCheck "Azure read access: $name" $(if ($missing.Count) { 'Missing' } else { 'OK' }) $true `
                $(if ($missing.Count) { "Missing actions: $($missing -join ', ')" } else { 'Core subscription read permissions confirmed; individual data sources may require additional access.' }) `
                'Assign/activate Reader on this subscription or a parent management group, then sign in again.'
            if (-not $SkipFinOps) {
                $cost = Test-WorkshopPermission $permissions 'Microsoft.CostManagement/query/read'
                New-WorkshopCheck "Cost Management: $name" $(if ($cost) { 'OK' } else { 'Warning' }) $false `
                    $(if ($cost) { 'Cost query permission confirmed; billing policies can still restrict data.' } else { 'Cost query permission not present at subscription scope.' }) `
                    'Assign/activate Cost Management Reader. Billing Reader at billing-account scope may also be needed for reservation utilization.'
            }
        } catch {
            New-WorkshopCheck "Azure read access: $name" 'Unknown' $true $_.Exception.Message `
                'Check network/sign-in and Reader access at subscription scope; retry. A failed query is not proof of a missing role.'
        }
    }

    if ($SkipGraphSecurity) {
        New-WorkshopCheck 'Entra / Graph security and identity' 'Skipped' $false '-SkipGraphSecurity: incidents, alerts, app credentials and guest users will not be collected.' ''
        New-WorkshopCheck 'Other optional data sources' 'Warning' $false `
            'Key Vault data-plane, billing-account and Defender for Endpoint access are checked during collection, not preflight.' `
            'Verify the README permission table and review per-source collection results.'
        return
    }
    $roleChecks = @(
        @{ Name = 'Security Reader'; Id = '5d6b6bb7-de71-4623-b4af-96380a352509'; Feature = 'Security incidents and alerts' }
        @{ Name = 'Global Reader'; Id = 'f2ef992c-3afb-46b9-b7cf-a126ee74c451'; Feature = 'Security incidents/alerts, app credentials and guest users' }
        @{ Name = 'Security Operator'; Id = '5f2222b1-57c3-48ba-8ad5-d4759f1fde6f'; Feature = 'Security incidents and alerts' }
        @{ Name = 'Security Administrator'; Id = '194ae4cb-b126-40b2-bd5b-6091b380977d'; Feature = 'Security incidents and alerts' }
        @{ Name = 'Directory Readers'; Id = '88d8e3e3-8f55-4a1e-953a-9b9898b8876b'; Feature = 'App credentials and guest users' }
        @{ Name = 'Cloud Application Administrator'; Id = '158c047a-c907-4556-b7ef-446551a6b5f7'; Feature = 'App credentials and guest users' }
        @{ Name = 'Application Administrator'; Id = '9b895d92-2cd3-44c7-9d02-a6ac2d5ea5c3'; Feature = 'App credentials and guest users' }
        @{ Name = 'Global Administrator'; Id = '62e90394-69f5-4237-9190-012177145e10'; Feature = 'Security and identity (existing assignment only; do not grant for this toolkit)' }
    )
    # Token claims confirm active roles only, not inactive/PIM-eligible assignments.
    try {
        $token = (Get-AzAccessToken -TenantId $TenantId -ErrorAction Stop).Token
        $plainToken = if ($token -is [System.Security.SecureString]) {
            [System.Net.NetworkCredential]::new('', $token).Password
        } else { [string]$token }
        $payload = $plainToken.Split('.')[1].Replace('-', '+').Replace('_', '/')
        $payload = $payload.PadRight($payload.Length + (4 - $payload.Length % 4) % 4, '=')
        $claims = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($payload)) | ConvertFrom-Json -ErrorAction Stop
        if (-not $claims.PSObject.Properties['wids']) {
            throw 'Sign-in token has no active directory-role claims (wids). Individual role membership cannot be verified.'
        }
        $roles = @($claims.wids)
        foreach ($check in $roleChecks) {
            $confirmed = $check.Id -in $roles
            $membership = if ($confirmed) {
                'YES - active role confirmed in the current sign-in token.'
            } else {
                'NO - not found in the current active-role claims; assigned or PIM-eligible membership is not ruled out.'
            }
            New-WorkshopCheck "Entra role: $($check.Name)" $(if ($confirmed) { 'OK' } else { 'Warning' }) $false `
                "$membership Feature: $($check.Feature). Role ID: $($check.Id)." `
                'These roles are alternatives, not all required. If the relevant Graph probe fails, verify one least-privilege supported role in Entra/PIM, activate it if eligible, then sign in again.'
        }
    } catch {
        foreach ($check in $roleChecks) {
            New-WorkshopCheck "Entra role: $($check.Name)" 'Unknown' $false `
                "UNKNOWN - $($_.Exception.Message) Feature: $($check.Feature). Role ID: $($check.Id)." `
                'Verify this role in Entra/PIM and sign in again. Unable to inspect active-role claims; this does not prove the role is missing.'
        }
    } finally {
        $plainToken = $null
        $token = $null
    }

    try {
        if (-not (Get-Module -ListAvailable Microsoft.Graph.Authentication)) {
            Install-Module Microsoft.Graph.Authentication -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
        }
        Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
        $scopes = @('Application.Read.All', 'User.Read.All')
        if (-not $SkipGraphSecurity) { $scopes += @('SecurityIncident.Read.All', 'SecurityAlert.Read.All') }
        $mgContext = Get-MgContext
        $account = (Get-AzContext).Account.Id
        if ($mgContext -and ($mgContext.TenantId -ne $TenantId -or $mgContext.Account -ne $account)) {
            Disconnect-MgGraph -ErrorAction Stop | Out-Null
            $mgContext = $null
        }
        if (-not $mgContext -or @($scopes | Where-Object { $_ -notin $mgContext.Scopes }).Count) {
            Connect-MgGraph -TenantId $TenantId -Scopes $scopes -ContextScope Process -NoWelcome -ErrorAction Stop | Out-Null
        }
        $mgContext = Get-MgContext
        if ($mgContext.TenantId -ne $TenantId -or $mgContext.Account -ne $account) {
            throw 'Microsoft Graph account/tenant does not match the Azure assessment account. Sign in with the same account.'
        }
        $probes = @(
            @{ Name = 'Graph application credentials'; Scope = 'Application.Read.All'; Uri = '/v1.0/applications?$top=1&$select=id,passwordCredentials,keyCredentials' },
            @{ Name = 'Graph guest users'; Scope = 'User.Read.All'; Uri = '/v1.0/users?$top=1&$select=id,userType' }
        )
        if (-not $SkipGraphSecurity) {
            $probes += @(
                @{ Name = 'Graph security incidents'; Scope = 'SecurityIncident.Read.All'; Uri = '/v1.0/security/incidents?$top=1&$select=id' },
                @{ Name = 'Graph security alerts'; Scope = 'SecurityAlert.Read.All'; Uri = '/v1.0/security/alerts_v2?$top=1&$select=id' }
            )
        }
        foreach ($probe in $probes) {
            try {
                if ($probe.Scope -notin $mgContext.Scopes) { throw "Missing delegated scope: $($probe.Scope)" }
                $null = Invoke-MgGraphRequest -Method GET -Uri $probe.Uri -ErrorAction Stop
                New-WorkshopCheck $probe.Name 'OK' $false 'Read-only API probe succeeded (including empty results).' ''
            } catch {
                New-WorkshopCheck $probe.Name 'Warning' $false $_.Exception.Message `
                    "Verify $($probe.Scope) admin consent, active Entra role, licensing and Conditional Access. Collection may be partial."
            }
        }
    } catch {
        New-WorkshopCheck 'Microsoft Graph permissions' 'Unknown' $false $_.Exception.Message `
            'Check Graph sign-in/admin consent and supported Entra roles. Optional security/identity sources may be unavailable.'
    }
    New-WorkshopCheck 'Other optional data sources' 'Warning' $false `
        'Not verified here: Key Vault data-plane access, billing-account reservation access, and Defender for Endpoint API access/licensing.' `
        'Verify the README permission table. Per-source results will be recorded in the Security SourceStatus sheet.'
}

function Show-WorkshopPreflight {
    param([string]$Title, [scriptblock]$GetChecks, [switch]$NonInteractive)

    $checks = @(& $GetChecks)
    $useGui = -not $NonInteractive -and [Environment]::UserInteractive -and $env:OS -eq 'Windows_NT'
    if ($useGui) {
        try {
            Add-Type -AssemblyName System.Windows.Forms, System.Drawing -ErrorAction Stop
        } catch {
            Write-Warning "Graphical prerequisite screen unavailable: $($_.Exception.Message). Using console."
            $useGui = $false
        }
    }
    if (-not $useGui) {
        do {
            Write-Host "`n$Title" -ForegroundColor Cyan
            foreach ($check in $checks) {
                $color = if ($check.Status -eq 'OK') { 'Green' } elseif ($check.Required -and $check.Status -ne 'Install') { 'Red' } else { 'Yellow' }
                Write-Host "[$($check.Status)] $($check.Name): $($check.Details)" -ForegroundColor $color
                if ($check.Status -ne 'OK' -and $check.Remediation) { Write-Host "  Fix: $($check.Remediation)" }
            }
            $ready = Test-WorkshopChecks $checks
            if ($NonInteractive -or [Console]::IsInputRedirected -or -not [Environment]::UserInteractive) {
                if (-not $ready) { throw 'Required prerequisites are missing or could not be verified. Assessment not started.' }
                return
            }
            $choice = Read-Host 'C = continue (required checks must pass), R = recheck, anything else = cancel'
            if ($choice -eq 'R') { $checks = @(& $GetChecks) }
            elseif ($choice -eq 'C' -and $ready) { return }
            elseif ($choice -ne 'C') { throw 'Prerequisite verification cancelled. Assessment not started.' }
        } while ($true)
    }

    $form = [System.Windows.Forms.Form]::new()
    $form.Text = $Title
    $form.Size = [System.Drawing.Size]::new(1080, 620)
    $form.MinimumSize = [System.Drawing.Size]::new(800, 450)
    $form.StartPosition = 'CenterScreen'
    $form.Font = [System.Drawing.Font]::new('Segoe UI', 10)
    $layout = [System.Windows.Forms.TableLayoutPanel]::new()
    $layout.Dock = 'Fill'
    $layout.ColumnCount = 1
    $layout.RowCount = 3
    $layout.Padding = [System.Windows.Forms.Padding]::new(16)
    [void]$layout.RowStyles.Add([System.Windows.Forms.RowStyle]::new('AutoSize'))
    [void]$layout.RowStyles.Add([System.Windows.Forms.RowStyle]::new('Percent', 100))
    [void]$layout.RowStyles.Add([System.Windows.Forms.RowStyle]::new('AutoSize'))
    $form.Controls.Add($layout)
    $summary = [System.Windows.Forms.Label]::new()
    $summary.AutoSize = $true
    $summary.Dock = 'Fill'
    $summary.Padding = [System.Windows.Forms.Padding]::new(0, 0, 0, 12)
    $layout.Controls.Add($summary, 0, 0)
    $grid = [System.Windows.Forms.DataGridView]::new()
    $grid.Dock = 'Fill'
    $grid.ReadOnly = $true
    $grid.AllowUserToAddRows = $false
    $grid.AllowUserToDeleteRows = $false
    $grid.RowHeadersVisible = $false
    $grid.AutoSizeRowsMode = 'AllCells'
    $grid.DefaultCellStyle.WrapMode = 'True'
    foreach ($column in @('Status', 'Requirement', 'Type', 'Details', 'How to fix')) {
        [void]$grid.Columns.Add($column, $column)
    }
    $grid.AutoSizeColumnsMode = 'Fill'
    $grid.Columns[0].FillWeight = 35
    $grid.Columns[1].FillWeight = 90
    $grid.Columns[2].FillWeight = 40
    $grid.Columns[3].FillWeight = 160
    $grid.Columns[4].FillWeight = 160
    $layout.Controls.Add($grid, 0, 1)
    $buttons = [System.Windows.Forms.FlowLayoutPanel]::new()
    $buttons.FlowDirection = 'RightToLeft'
    $buttons.AutoSize = $true
    $buttons.Dock = 'Fill'
    $continue = [System.Windows.Forms.Button]::new()
    $continue.Text = 'Continue'
    $continue.AutoSize = $true
    $continue.DialogResult = 'OK'
    $cancel = [System.Windows.Forms.Button]::new()
    $cancel.Text = 'Cancel'
    $cancel.AutoSize = $true
    $cancel.DialogResult = 'Cancel'
    $recheck = [System.Windows.Forms.Button]::new()
    $recheck.Text = 'Recheck'
    $recheck.AutoSize = $true
    $buttons.Controls.AddRange(@($continue, $cancel, $recheck))
    $layout.Controls.Add($buttons, 0, 2)
    $refresh = {
        param($Rows)
        $grid.Rows.Clear()
        foreach ($check in $Rows) {
            $index = $grid.Rows.Add([object[]]@($check.Status, $check.Name, $(if ($check.Required) { 'Required' } else { 'Optional' }), $check.Details, $check.Remediation))
            $grid.Rows[$index].DefaultCellStyle.ForeColor = if ($check.Status -eq 'OK') {
                [System.Drawing.Color]::DarkGreen
            } elseif ($check.Required -and $check.Status -ne 'Install') { [System.Drawing.Color]::Firebrick } else { [System.Drawing.Color]::DarkGoldenrod }
        }
        $continue.Enabled = Test-WorkshopChecks $Rows
        $summary.Text = if ($continue.Enabled) {
            'Ready to continue. Items marked Install will be installed after confirmation. Review optional warnings. Previous output is unchanged.'
        } else { 'Resolve required checks before continuing. Optional warnings do not block the assessment.' }
    }
    & $refresh $checks
    $recheck.add_Click({
        $form.UseWaitCursor = $true
        $recheck.Enabled = $false
        try { & $refresh @(& $GetChecks) }
        catch {
            $continue.Enabled = $false
            $summary.Text = "Verification failed: $($_.Exception.Message)"
        } finally {
            $form.UseWaitCursor = $false
            $recheck.Enabled = $true
        }
    })
    $form.AcceptButton = $continue
    $form.CancelButton = $cancel
    try { $result = $form.ShowDialog() } finally { $form.Dispose() }
    if ($result -ne [System.Windows.Forms.DialogResult]::OK) {
        throw 'Prerequisite verification cancelled. Assessment not started.'
    }
}

if ($ShowMissingPowerShell) {
    Show-WorkshopPreflight -Title 'Azure Workshop - Local prerequisites (1/2)' -GetChecks {
        Get-WorkshopLocalChecks -Python (Resolve-PythonCommand) `
            -RequiredModules @('Az.Accounts', 'Az.Resources', 'Az.ResourceGraph', 'Az.Monitor', 'ImportExcel')
    }
    exit 1
}

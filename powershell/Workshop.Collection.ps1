function Get-WorkshopCollectionThrottle {
    $value = 4
    if ($env:AZWORKSHOP_COLLECTION_THROTTLE) {
        $parsed = 0
        if (-not [int]::TryParse($env:AZWORKSHOP_COLLECTION_THROTTLE, [ref]$parsed) -or $parsed -lt 1 -or $parsed -gt 16) {
            throw 'AZWORKSHOP_COLLECTION_THROTTLE must be an integer between 1 and 16.'
        }
        $value = $parsed
    }
    return $value
}

function Get-WorkshopLiteralQueries {
    param([string]$Path, [string[]]$CommandNames)

    $parseErrors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$null, [ref]$parseErrors)
    if ($parseErrors.Count) { throw "Cannot read collection queries from $Path : $($parseErrors[0].Message)" }
    $commands = $ast.FindAll({
        param($node)
        $node -is [System.Management.Automation.Language.CommandAst] -and $node.GetCommandName() -in $CommandNames
    }, $true)
    foreach ($command in $commands) {
        $ancestor = $command.Parent
        $conditional = $false
        while ($ancestor) {
            if ($ancestor -is [System.Management.Automation.Language.FunctionDefinitionAst] -or
                $ancestor -is [System.Management.Automation.Language.IfStatementAst] -or
                $ancestor -is [System.Management.Automation.Language.TryStatementAst] -or
                $ancestor -is [System.Management.Automation.Language.CatchClauseAst] -or
                $ancestor -is [System.Management.Automation.Language.LoopStatementAst]) {
                $conditional = $true
                break
            }
            $ancestor = $ancestor.Parent
        }
        if ($conditional) { continue }
        $elements = $command.CommandElements
        for ($i = 1; $i -lt $elements.Count - 1; $i++) {
            if ($elements[$i] -is [System.Management.Automation.Language.CommandParameterAst] -and
                $elements[$i].ParameterName -eq 'Query' -and
                $elements[$i + 1] -is [System.Management.Automation.Language.StringConstantExpressionAst]) {
                $elements[$i + 1].Value
            }
        }
    }
}

function Invoke-WorkshopCollectionRequest {
    param($Request, [string[]]$SubscriptionIds, $DefaultProfile, [int]$MaxAttempts = 6, [int]$MaxDelay = 60)

    $rows = [System.Collections.Generic.List[object]]::new()
    $pages = [System.Collections.Generic.List[object]]::new()
    $seen = [System.Collections.Generic.HashSet[string]]::new()
    $continuation = $null
    try {
        if ($Request.Kind -eq 'Vault') {
            foreach ($kind in @('Secret', 'Certificate')) {
                try {
                    $command = if ($kind -eq 'Secret') { 'Get-AzKeyVaultSecret' } else { 'Get-AzKeyVaultCertificate' }
                    $items = @(& $command -VaultName $Request.Vault.name -DefaultProfile $DefaultProfile -ErrorAction Stop)
                    foreach ($item in $items) {
                        $rows.Add([PSCustomObject]@{
                            VaultName = $Request.Vault.name; ItemType = $kind; ItemName = $item.Name
                            Enabled = $item.Enabled; ExpiresOn = $item.Expires
                            DaysUntilExpiry = if ($item.Expires) { [math]::Round(($item.Expires - $Request.Now).TotalDays) } else { $null }
                            ResourceGroup = $Request.Vault.resourceGroup; SubscriptionId = $Request.Vault.subscriptionId
                        })
                    }
                } catch {
                    Write-Warning "Could not read $kind metadata for vault $($Request.Vault.name): $($_.Exception.Message)"
                }
            }
            return [PSCustomObject]@{ Key = $Request.Key; Rows = $rows.ToArray(); Response = $null; Error = $null }
        }
        do {
            $attempt = 0
            do {
                try {
                    if ($Request.Kind -eq 'Graph') {
                        $parameters = @{ Query = $Request.Query; First = 1000; ErrorAction = 'Stop' }
                        if ($SubscriptionIds.Count -gt 0) { $parameters.Subscription = $SubscriptionIds }
                        if ($DefaultProfile) { $parameters.DefaultProfile = $DefaultProfile }
                        if ($continuation) { $parameters.SkipToken = $continuation }
                        $page = Search-AzGraph @parameters
                    } else {
                        $parameters = @{ Uri = $(if ($continuation) { $continuation } else { $Request.Uri }); Method = $Request.Method; Headers = $Request.Headers; TimeoutSec = 60; ErrorAction = 'Stop' }
                        if ($Request.Body) { $parameters.Body = $Request.Body }
                        $page = Invoke-RestMethod @parameters
                    }
                    break
                } catch {
                    $attempt++
                    $statusCode = 0
                    try { $statusCode = [int]$_.Exception.Response.StatusCode } catch { }
                    $transient = $statusCode -in @(408, 429, 500, 502, 503, 504) -or
                        $_.Exception.Message -match '429|too many requests|throttl|gateway timeout|server error|service unavailable'
                    if ($attempt -ge $MaxAttempts -or -not $transient) { throw }
                    $retryAfter = 0
                    try { $retryAfter = [int]$_.Exception.Response.Headers['Retry-After'] } catch { }
                    $delay = if ($retryAfter -gt 0) { $retryAfter } else { [math]::Min($MaxDelay, [math]::Pow(2, $attempt)) }
                    Write-Warning "Collection request throttled or unavailable; retrying in $delay seconds (attempt $attempt/$MaxAttempts)."
                    Start-Sleep -Seconds $delay
                }
            } while ($true)

            if ($Request.Kind -eq 'Graph') {
                foreach ($row in @($page.Data)) { if ($null -ne $row) { $rows.Add($row) } }
                $continuation = $page.SkipToken
            } else {
                $pages.Add($page)
                $continuation = if ($page.nextLink) { $page.nextLink } else { $page.properties.nextLink }
                if ($continuation) {
                    $nextUri = [uri]$continuation
                    $originalUri = [uri]$Request.Uri
                    if (-not $nextUri.IsAbsoluteUri) { $nextUri = [uri]::new($originalUri, $continuation) }
                    if ($nextUri.Scheme -ne 'https' -or $nextUri.Host -ne $originalUri.Host) {
                        throw 'Collection API returned an invalid continuation URL.'
                    }
                    $continuation = $nextUri.AbsoluteUri
                }
            }
            if ($continuation -and -not $seen.Add([string]$continuation)) {
                throw 'Collection API returned a repeated continuation token.'
            }
        } while ($continuation)

        $response = $null
        if ($Request.Kind -eq 'Rest') {
            $response = $pages[0]
            if ($response.PSObject.Properties.Name -contains 'value') {
                foreach ($page in $pages) {
                    foreach ($row in @($page.value)) { if ($null -ne $row) { $rows.Add($row) } }
                }
                $response.value = $rows.ToArray()
            } elseif ($response.properties.PSObject.Properties.Name -contains 'rows') {
                foreach ($page in $pages) {
                    foreach ($row in $page.properties.rows) { $rows.Add($row) }
                }
                $response.properties.rows = $rows.ToArray()
            }
            if ($response.PSObject.Properties.Name -contains 'nextLink') { $response.nextLink = $null }
            if ($response.properties.PSObject.Properties.Name -contains 'nextLink') { $response.properties.nextLink = $null }
        }
        return [PSCustomObject]@{ Key = $Request.Key; Rows = $rows.ToArray(); Response = $response; Error = $null }
    } catch {
        return [PSCustomObject]@{ Key = $Request.Key; Rows = @(); Response = $null; Error = $_ }
    }
}

function Invoke-WorkshopCollectionBatch {
    [CmdletBinding()]
    param([object[]]$Requests, [string[]]$SubscriptionIds, $DefaultProfile,
        [int]$ThrottleLimit = (Get-WorkshopCollectionThrottle), [int]$MaxAttempts = 6, [int]$MaxDelay = 60)

    $results = [System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    if ($Requests.Count -eq 0) { return $results }
    if ($ThrottleLimit -lt 1 -or $ThrottleLimit -gt 16) { throw 'Collection throttle must be between 1 and 16.' }
    $unique = [System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    foreach ($request in $Requests) {
        if ($unique.ContainsKey($request.Key)) {
            $previous = $unique[$request.Key]
            if ($previous.Kind -ne $request.Kind -or $previous.Query -cne $request.Query -or
                $previous.Uri -cne $request.Uri -or $previous.Method -ne $request.Method -or $previous.Body -cne $request.Body) {
                throw 'Different collection requests cannot use the same cache key.'
            }
        }
        $unique[$request.Key] = $request
    }
    if ($ThrottleLimit -eq 1 -or $PSVersionTable.PSVersion.Major -lt 7) {
        foreach ($request in $unique.Values) {
            $result = Invoke-WorkshopCollectionRequest $request $SubscriptionIds $DefaultProfile $MaxAttempts $MaxDelay
            $results[$result.Key] = $result
        }
    } else {
        $worker = ${function:Invoke-WorkshopCollectionRequest}.ToString()
        $modules = @($unique.Values.Kind | Sort-Object -Unique | ForEach-Object {
            $command = switch ($_) {
                'Graph' { 'Search-AzGraph' }
                'Vault' { 'Get-AzKeyVaultSecret' }
                default { 'Invoke-RestMethod' }
            }
            (Get-Command $command -ErrorAction Stop).Module.Path
        } | Where-Object { $_ } | Sort-Object -Unique)
        $workerErrors = @()
        $completed = @($unique.Values | ForEach-Object -Parallel {
            foreach ($modulePath in $using:modules) { Import-Module $modulePath -ErrorAction Stop }
            ${function:Invoke-WorkshopCollectionRequest} = $using:worker
            Invoke-WorkshopCollectionRequest $_ $using:SubscriptionIds $using:DefaultProfile $using:MaxAttempts $using:MaxDelay
        } -ThrottleLimit $ThrottleLimit -ErrorVariable +workerErrors)
        if ($workerErrors.Count) { throw "Collection worker failed: $($workerErrors[0])" }
        foreach ($result in $completed) { $results[$result.Key] = $result }
    }
    foreach ($request in $unique.Values) {
        if (-not $results.ContainsKey($request.Key)) {
            throw "Collection worker did not return a result for $($request.Kind) request."
        }
    }
    return $results
}

function Invoke-WorkshopGraphBatch {
    param([string[]]$Queries, [string[]]$SubscriptionIds, [int]$MaxAttempts = 6, [int]$MaxDelay = 60)

    $requests = @($Queries | ForEach-Object { [PSCustomObject]@{ Kind = 'Graph'; Key = $_; Query = $_ } })
    Invoke-WorkshopCollectionBatch -Requests $requests -SubscriptionIds $SubscriptionIds -DefaultProfile (Get-AzContext) -MaxAttempts $MaxAttempts -MaxDelay $MaxDelay
}

function Get-WorkshopCachedRows {
    param($Cache, [string]$Query)
    $result = $Cache[$Query]
    if ($result.Error) { throw $result.Error }
    return $result.Rows
}

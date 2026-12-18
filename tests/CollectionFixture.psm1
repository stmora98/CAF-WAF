function Search-AzGraph {
    param($Query, $Subscription, $First, $SkipToken, $DefaultProfile, $ErrorAction)
    [WorkshopCollectionCounter]::Enter()
    try {
        Start-Sleep -Milliseconds 150
        if ($Subscription -join ',' -ne 'sub-a,sub-b' -or $DefaultProfile.Name -ne 'test-context') {
            throw 'Collection scope or immutable context was lost.'
        }
        if ($Query -eq 'forbidden') { throw 'HTTP 403 forbidden fixture' }
        if ($Query -eq 'throttle' -and [WorkshopCollectionCounter]::Attempts.AddOrUpdate('throttle', 1, { param($key, $old) $old + 1 }) -eq 1) {
            throw 'HTTP 429 throttled fixture'
        }
        $page = if ($SkipToken) { [int]$SkipToken } else { 1 }
        [PSCustomObject]@{
            Data = @([PSCustomObject]@{ Id = "$Query-$page"; Subscription = $Subscription[0] })
            SkipToken = if ($Query -eq 'repeat') { '2' } elseif ($page -lt 3) { [string]($page + 1) } else { $null }
        }
    } finally { [WorkshopCollectionCounter]::Exit() }
}

function Invoke-RestMethod {
    param($Uri, $Method, $Headers, $Body, $TimeoutSec, $ErrorAction)
    [WorkshopCollectionCounter]::Enter()
    try {
        Start-Sleep -Milliseconds 30
        $page = if ($Uri -match 'page=2') { 2 } else { 1 }
        if ($Uri -match 'cost') {
            if ($Method -ne 'POST' -or $Body -ne '{"type":"ActualCost"}') { throw 'Cost query body or method was lost.' }
            [PSCustomObject]@{ properties = [PSCustomObject]@{
                columns = @([PSCustomObject]@{ name = 'Cost' })
                rows = @(, @(($page * 10), 'USD'))
                nextLink = if ($page -eq 1) { 'https://management.azure.com/fixture/cost?page=2' } else { $null }
            } }
        } else {
            [PSCustomObject]@{ value = @([PSCustomObject]@{ Id = "rest-$page" }); nextLink = if ($page -eq 1) { 'https://management.azure.com/fixture/value?page=2' } else { $null } }
        }
    } finally { [WorkshopCollectionCounter]::Exit() }
}
function Get-AzKeyVaultSecret {
    param($VaultName, $DefaultProfile, $ErrorAction)
    if ($VaultName -eq 'denied') { throw 'Secret metadata access denied' }
    [PSCustomObject]@{ Name = 'secret'; Enabled = $true; Expires = [datetime]'2027-01-10' }
}
function Get-AzKeyVaultCertificate {
    param($VaultName, $DefaultProfile, $ErrorAction)
    [PSCustomObject]@{ Name = 'certificate'; Enabled = $true; Expires = $null }
}
Export-ModuleMember -Function Search-AzGraph, Invoke-RestMethod, Get-AzKeyVaultSecret, Get-AzKeyVaultCertificate

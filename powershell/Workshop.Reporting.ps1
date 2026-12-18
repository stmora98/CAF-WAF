function New-WorkshopPhaseResult {
    param([string]$Name, [string]$Status = 'Completed')

    [PSCustomObject]@{
        Phase = $Name
        Status = $Status
        Workbooks = @()
        Issues = [System.Collections.Generic.List[object]]::new()
    }
}

function Add-WorkshopIssue {
    param($Result, [string]$Kind, [string]$Source, [string]$Details)

    if (-not ($Result.Issues | Where-Object { $_.Kind -eq $Kind -and $_.Source -eq $Source -and $_.Details -eq $Details })) {
        $Result.Issues.Add([PSCustomObject]@{ Kind = $Kind; Source = $Source; Details = $Details })
    }
    if ($Kind -in @('Error', 'Warning', 'MissingData') -and $Result.Status -eq 'Completed') {
        $Result.Status = 'Partial'
    }
}

function Read-WorkshopWorkbookDiagnostics {
    param($Result, [string]$Path)

    $package = $null
    try {
        $package = Open-ExcelPackage -Path $Path -ErrorAction Stop
        $sheets = @($package.Workbook.Worksheets)
        if ($sheets.Count -eq 0) { throw 'Workbook contains no worksheets.' }
        foreach ($sheet in $sheets) {
            $source = "$(Split-Path $Path -Leaf)/$($sheet.Name)"
            $rows = @(Import-Excel -ExcelPackage $package -WorksheetName $sheet.Name -ErrorAction Stop)
            if ($rows.Count -eq 0) {
                Add-WorkshopIssue $Result 'NoData' $source 'The query returned no rows; this alone does not indicate a collection failure.'
            }
            foreach ($row in $rows) {
                if ($sheet.Name -eq 'SourceStatus') {
                    if ($row.Status -ne 'Available') {
                        $kind = switch ($row.Status) {
                            'NoData' { 'NoData' }
                            'Skipped' { 'Skipped' }
                            default { 'MissingData' }
                        }
                        $details = "$($row.Source): $($row.Status). $($row.Details)"
                        if ($row.RequiredAccess) { $details += " Required access: $($row.RequiredAccess)" }
                        Add-WorkshopIssue $Result $kind $source $details
                    }
                    continue
                }
                if ($sheet.Name -eq 'QueryErrors') {
                    Add-WorkshopIssue $Result 'MissingData' $source "$($row.Service): $($row.Error)"
                    continue
                }
                $messages = @($row.PSObject.Properties | Where-Object {
                    $_.Name -in @('Result', 'DataStatus', 'Message', 'Assessment', 'Sizing', 'Activity', 'Destinations') -and
                    [string]$_.Value -match '(?i)^(no (data|resources|results|findings|non-compliant|actual cost|reservation|budgets?)|nodata|error/|unavailable|forbidden|collection failed)'
                } | ForEach-Object { [string]$_.Value })
                if ($messages.Count -gt 0) {
                    $identity = @($row.Name, $row.ResourceId, $row.Subscription | Where-Object { $_ }) -join ' / '
                    $details = ($messages -join '; ')
                    if ($identity) { $details = "$identity - $details" }
                    $kind = if ($details -match '(?i)permission|unavailable|forbidden|error/|failed') { 'MissingData' } else { 'NoData' }
                    Add-WorkshopIssue $Result $kind $source $details
                }
            }
        }
    } catch {
        Add-WorkshopIssue $Result 'Error' (Split-Path $Path -Leaf) "Cannot inspect workbook: $($_.Exception.Message)"
        $Result.Status = 'Failed'
    } finally {
        if ($package) { $package.Dispose() }
    }
}

function Invoke-PhaseWithValidation {
    param(
        [string]$Name,
        [string]$ScriptPath,
        [string]$OutputFolder,
        [string]$WorkbookPattern = '*.xlsx',
        [int]$MaxAttempts = 3,
        [hashtable]$ScriptArgs = @{}
    )

    $result = New-WorkshopPhaseResult $Name
    $baseline = @{}
    foreach ($file in @(Get-ChildItem -LiteralPath $OutputFolder -Filter $WorkbookPattern -File -ErrorAction Stop)) {
        $baseline[$file.FullName] = "$($file.LastWriteTimeUtc.Ticks):$($file.Length)"
    }
    for ($attempt = 1; $attempt -le $MaxAttempts; $attempt++) {
        try {
            & $ScriptPath @ScriptArgs *>&1 | ForEach-Object {
                if ($_ -is [System.Management.Automation.ErrorRecord]) {
                    Add-WorkshopIssue $result 'Error' "Attempt $attempt" $_.ToString()
                } elseif ($_ -is [System.Management.Automation.WarningRecord]) {
                    Add-WorkshopIssue $result 'Warning' "Attempt $attempt" $_.Message
                } elseif ($_ -is [System.Management.Automation.InformationRecord] -and
                    $_.ToString() -match '(?i)^\s*(!\s|⚠)|skipped:') {
                    Add-WorkshopIssue $result 'Warning' "Attempt $attempt" $_.ToString()
                }
                Write-Host $_
            }
        } catch {
            Add-WorkshopIssue $result 'Error' "Attempt $attempt" $_.Exception.Message
            Write-Warning "$Name error: $($_.Exception.Message)"
        }

        $workbooks = @(Get-ChildItem -LiteralPath $OutputFolder -Filter $WorkbookPattern -File |
            Where-Object { $baseline[$_.FullName] -ne "$($_.LastWriteTimeUtc.Ticks):$($_.Length)" } |
            Sort-Object LastWriteTimeUtc -Descending)
        if ($workbooks.Count -gt 0) {
            $result.Workbooks = @($workbooks[0].FullName)
            Read-WorkshopWorkbookDiagnostics -Result $result -Path $workbooks[0].FullName
            if ($result.Status -ne 'Failed') { return $result }
        } else {
            Add-WorkshopIssue $result 'MissingData' "Attempt $attempt" "No new $WorkbookPattern workbook was produced in $OutputFolder."
        }
        if ($attempt -lt $MaxAttempts) {
            Write-Warning "$Name has no readable workbook (attempt $attempt/$MaxAttempts). Retrying..."
            Start-Sleep -Seconds 5
            $result.Status = 'Partial'
        }
    }
    $result.Status = 'Failed'
    return $result
}

function Write-WorkshopSummary {
    param([object[]]$Results, [string]$OutputDir, [datetime]$StartTime, [object[]]$Subscriptions)

    $failed = @($Results | Where-Object Status -eq 'Failed').Count
    $partial = @($Results | Where-Object Status -eq 'Partial').Count
    $status = if ($failed) { 'Failed' } elseif ($partial) { 'Partial' } else { 'Completed' }
    $summary = [ordered]@{
        Status = $status
        StartedAt = $StartTime.ToString('o')
        FinishedAt = (Get-Date).ToString('o')
        Subscriptions = @($Subscriptions | Select-Object Name, Id)
        Phases = @($Results)
    }
    $summaryPath = Join-Path $OutputDir 'AssessmentSummary.json'
    $summary | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $summaryPath -Encoding utf8 -ErrorAction Stop

    Write-Host "`nASSESSMENT SUMMARY: $status" -ForegroundColor $(if ($failed) { 'Red' } elseif ($partial) { 'Yellow' } else { 'Green' })
    Write-Host "Duration: $([math]::Round(((Get-Date) - $StartTime).TotalMinutes, 1)) minutes"
    Write-Host "Subscriptions selected ($($Subscriptions.Count)):"
    foreach ($sub in $Subscriptions) { Write-Host "  - $($sub.Name) ($($sub.Id))" }
    foreach ($result in $Results) { Write-Host "  $($result.Phase): $($result.Status)" }
    foreach ($category in @(
        @{ Title = 'ERRORS'; Kinds = @('Error') },
        @{ Title = 'WARNINGS / INCOMPLETE DATA'; Kinds = @('Warning', 'MissingData') },
        @{ Title = 'NO DATA RETURNED (not necessarily an error)'; Kinds = @('NoData') },
        @{ Title = 'SKIPPED BY REQUEST'; Kinds = @('Skipped') }
    )) {
        Write-Host "`n$($category.Title):"
        $count = 0
        foreach ($result in $Results) {
            foreach ($issue in @($result.Issues | Where-Object Kind -in $category.Kinds)) {
                Write-Host "  [$($result.Phase) / $($issue.Source)] $($issue.Details)"
                $count++
            }
        }
        if ($count -eq 0) { Write-Host '  None recorded.' }
    }
    Write-Host "`nOutput: $OutputDir"
    Write-Host "Persistent summary: $summaryPath"
}

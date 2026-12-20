[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$WorkbookTemplate,

    [string]$RepositoryRoot = (Join-Path $PSScriptRoot ".."),

    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$OutputDirectory,

    [ValidateRange(30, 3600)]
    [int]$TimeoutSeconds = 300
)

# D3a native operator harness. Run this only on Windows with Microsoft 365
# Excel Desktop. Every source and workbook is a copy under the private output
# directory; the repository and D2 baseline are never modified. S27 is kept as
# a native discovery case in the operator case manifest, not simulated in this
# PowerShell process.
$ErrorActionPreference = "Stop"
$excel = $null
$results = [System.Collections.Generic.List[object]]::new()

function Normalize-DirectoryPath {
    param([Parameter(Mandatory = $true)][string]$Path)
    return ([System.IO.Path]::GetFullPath($Path)).TrimEnd([System.IO.Path]::DirectorySeparatorChar, [System.IO.Path]::AltDirectorySeparatorChar)
}

function Test-PathWithin {
    param([Parameter(Mandatory = $true)][string]$Candidate, [Parameter(Mandatory = $true)][string]$Parent)
    $candidateValue = (Normalize-DirectoryPath $Candidate) + [System.IO.Path]::DirectorySeparatorChar
    $parentValue = (Normalize-DirectoryPath $Parent) + [System.IO.Path]::DirectorySeparatorChar
    return $candidateValue.StartsWith($parentValue, [System.StringComparison]::OrdinalIgnoreCase)
}

function Assert-NoReparsePoint {
    param([Parameter(Mandatory = $true)][string]$Path)
    $current = [System.IO.Path]::GetFullPath($Path)
    while (-not [string]::IsNullOrWhiteSpace($current)) {
        if (Test-Path -LiteralPath $current) {
            $item = Get-Item -LiteralPath $current -Force
            if (($item.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
                throw "Refusing a reparse-point path: $current"
            }
        }
        $parent = Split-Path -Parent $current
        if ([string]::IsNullOrWhiteSpace($parent) -or $parent -eq $current) { break }
        $current = $parent
    }
}

function Release-ComObject {
    param([object]$Value)
    if ($null -ne $Value -and [System.Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value)
    }
}

function Get-ListObject {
    param([object]$Book, [string]$Name)
    foreach ($sheet in $Book.Worksheets) {
        foreach ($table in $sheet.ListObjects) {
            if ([string]$table.Name -eq $Name) { return $table }
        }
    }
    return $null
}

function Set-SourceFolder {
    param([object]$Book, [string]$SourcePath)
    $table = Get-ListObject $Book "cfg_Settings"
    if ($null -eq $table) { throw "cfg_Settings was not found in the prepared workbook." }
    $headers = @($table.HeaderRowRange.Value2)
    $settingColumn = -1
    $valueColumn = -1
    for ($column = 0; $column -lt $headers.Count; $column++) {
        if ([string]$headers[$column] -eq "Setting") { $settingColumn = $column + 1 }
        if ([string]$headers[$column] -eq "Value") { $valueColumn = $column + 1 }
    }
    if ($settingColumn -lt 1 -or $valueColumn -lt 1) { throw "cfg_Settings has no Setting/Value columns." }
    $body = $table.DataBodyRange
    for ($row = 1; $row -le $body.Rows.Count; $row++) {
        if ([string]$body.Cells.Item($row, $settingColumn).Value2 -eq "SourceFolder") {
            $body.Cells.Item($row, $valueColumn).Value2 = $SourcePath
            return
        }
    }
    throw "cfg_Settings has no SourceFolder row."
}

function Set-ForegroundRefresh {
    param([object]$Book)
    foreach ($connection in $Book.Connections) {
        try { $connection.OLEDBConnection.BackgroundQuery = $false } catch { }
    }
}

function Wait-ForRefresh {
    param([object]$Book, [int]$Seconds)
    $deadline = [DateTime]::UtcNow.AddSeconds($Seconds)
    do {
        $refreshing = $false
        foreach ($connection in $Book.Connections) {
            try { if ($connection.OLEDBConnection.Refreshing) { $refreshing = $true } } catch { }
        }
        foreach ($sheet in $Book.Worksheets) {
            foreach ($queryTable in $sheet.QueryTables) {
                try { if ($queryTable.Refreshing) { $refreshing = $true } } catch { }
            }
        }
        if (-not $refreshing) {
            try { $Book.Application.CalculateUntilAsyncQueriesDone() } catch { }
            return
        }
        Start-Sleep -Seconds 1
    } while ([DateTime]::UtcNow -lt $deadline)
    throw "Refresh timeout exceeded; only the workbook created by this harness will be closed."
}

function Read-SnapshotRecords {
    param([object]$Book)
    $table = Get-ListObject $Book "tbl_fact_Operations"
    if ($null -eq $table) { $table = Get-ListObject $Book "fact_Operations" }
    if ($null -eq $table) { throw "The loaded fact_Operations table was not found." }
    $headers = @($table.HeaderRowRange.Value2)
    $body = $table.DataBodyRange
    if ($null -eq $body -or $body.Rows.Count -eq 0) { throw "The snapshot table has no rows." }
    $records = [System.Collections.Generic.List[object]]::new()
    for ($row = 1; $row -le $body.Rows.Count; $row++) {
        $record = [ordered]@{}
        for ($column = 0; $column -lt $headers.Count; $column++) {
            $record[[string]$headers[$column]] = $body.Cells.Item($row, $column + 1).Value2
        }
        $records.Add([pscustomobject]$record)
    }
    return $records
}

function Get-CodeSet {
    param([object[]]$Records, [string]$Severity)
    return @($Records | Where-Object { [string]$_.RecordType -eq "DIAGNOSTIC" -and [string]$_.Severity -eq $Severity } | ForEach-Object { [string]$_.Code } | Sort-Object -Unique)
}

function Ratio-Text {
    param([object]$Numerator, [object]$Denominator)
    if ([double]$Denominator -eq 0) { return $null }
    return "{0}/{1}" -f ([int64]$Numerator), ([int64]$Denominator)
}

function Assert-KpiOracle {
    param([object]$Records, [object]$ExpectedScenario)
    if ($null -eq $ExpectedScenario) { return }
    foreach ($weekProperty in $ExpectedScenario.weeks.psobject.Properties) {
        $week = $weekProperty.Name
        foreach ($scopeProperty in $weekProperty.Value.psobject.Properties) {
            $scope = $scopeProperty.Name
            $expected = @($scopeProperty.Value)
            $row = @($Records | Where-Object { [string]$_.RecordType -eq "AGGREGATE" -and [string]$_.WeekStart -like "$week*" -and [string]$_.MetricScope -eq $scope })
            if ($row.Count -ne 1) { throw "Expected one aggregate for $week/$scope; found $($row.Count)." }
            $actual = @(
                [int64]$row[0].PlannedTotal,
                [int64]$row[0].ProducedTotal,
                [int64]$row[0].ScrapTotal,
                [int64]$row[0].GoodTotal,
                (Ratio-Text $row[0].ProducedTotal $row[0].PlannedTotal),
                (Ratio-Text $row[0].ScrapTotal $row[0].ProducedTotal)
            )
            if (($actual | ConvertTo-Json -Compress) -ne ($expected | ConvertTo-Json -Compress)) {
                throw "KPI oracle mismatch for $week/$scope."
            }
        }
    }
}

function Assert-Snapshot {
    param([object[]]$Records, [object]$Expected, [object]$KpiExpected)
    $statusRows = @($Records | Where-Object { [string]$_.RecordType -eq "STATUS" })
    if ($statusRows.Count -ne 1) { throw "Expected exactly one STATUS row; found $($statusRows.Count)." }
    $status = [string]$statusRows[0].Status
    if ($status -ne [string]$Expected.status) { throw "Status mismatch: $status versus $($Expected.status)." }
    $ids = @($Records | ForEach-Object { [string]$_.SnapshotId } | Sort-Object -Unique)
    $timestamps = @($Records | ForEach-Object { [string]$_.EvaluationTimestampUtc } | Sort-Object -Unique)
    if ($ids.Count -ne 1 -or $timestamps.Count -ne 1 -or [string]::IsNullOrWhiteSpace($ids[0])) { throw "Snapshot identity is not stable across loaded records." }
    $errorCodes = @(Get-CodeSet $Records "ERROR")
    $warningCodes = @(Get-CodeSet $Records "WARNING")
    $infoCodes = @(Get-CodeSet $Records "INFO")
    foreach ($pair in @(@($errorCodes, @($Expected.error_codes)), @($warningCodes, @($Expected.warning_codes)), @($infoCodes, @($Expected.info_codes)))) {
        if (($pair[0] | ConvertTo-Json -Compress) -ne ($pair[1] | ConvertTo-Json -Compress)) { throw "Diagnostic code set mismatch." }
    }
    $factCount = @($Records | Where-Object { [string]$_.RecordType -eq "FACT" }).Count
    $aggregateCount = @($Records | Where-Object { [string]$_.RecordType -eq "AGGREGATE" }).Count
    if ($factCount -ne [int]$Expected.expected_fact_rows -or $aggregateCount -ne [int]$Expected.expected_aggregate_rows) { throw "FACT/AGGREGATE count mismatch." }
    if ($status -eq "INVALID" -and ($factCount -ne 0 -or $aggregateCount -ne 0)) { throw "INVALID snapshot contains FACT or AGGREGATE rows." }
    Assert-KpiOracle $Records $KpiExpected
    return [ordered]@{ Status = "PASS"; ActualStatus = $status; FactRows = $factCount; AggregateRows = $aggregateCount; SnapshotId = $ids[0]; EvaluationTimestampUtc = $timestamps[0]; ErrorCodes = $errorCodes; WarningCodes = $warningCodes; InfoCodes = $infoCodes }
}

function Add-NotRunResult {
    param([string]$Scenario, [string]$Reason)
    $results.Add([ordered]@{ Scenario = $Scenario; NativeStatus = "NOT RUN"; Reason = $Reason })
}

$repo = Normalize-DirectoryPath $RepositoryRoot
$output = Normalize-DirectoryPath $OutputDirectory
$template = [System.IO.Path]::GetFullPath($WorkbookTemplate)
if (-not (Test-Path -LiteralPath $repo -PathType Container)) { throw "RepositoryRoot does not exist." }
if (-not (Test-Path -LiteralPath $template -PathType Leaf)) { throw "WorkbookTemplate does not exist." }
Assert-NoReparsePoint $repo
Assert-NoReparsePoint (Split-Path -Parent $template)
if (Test-PathWithin $output $repo) { throw "OutputDirectory must be outside the repository checkout." }
if (Test-Path -LiteralPath $output) { throw "OutputDirectory already exists; choose a new dedicated evidence directory." }
Assert-NoReparsePoint (Split-Path -Parent $output)
New-Item -ItemType Directory -Path $output -Force | Out-Null
$runRoot = Join-Path $output ("D3a-native-" + [DateTime]::UtcNow.ToString("yyyyMMddTHHmmssZ"))
New-Item -ItemType Directory -Path $runRoot -Force | Out-Null
$scenarioRoot = Join-Path $repo "scenarios"
$matrix = Get-Content -LiteralPath (Join-Path $repo "tests\d3a_scenario_matrix.json") -Raw -Encoding UTF8 | ConvertFrom-Json
$kpiOracle = Get-Content -LiteralPath (Join-Path $repo "tests\d3a_expected_kpis.json") -Raw -Encoding UTF8 | ConvertFrom-Json
$operatorCases = Get-Content -LiteralPath (Join-Path $repo "tests\d3a_operator_cases.json") -Raw -Encoding UTF8 | ConvertFrom-Json
$mSourceHashes = [ordered]@{}
foreach ($mSource in Get-ChildItem -LiteralPath (Join-Path $repo "power-query") -Filter "*.m" -File | Sort-Object Name) {
    $mSourceHashes[$mSource.Name] = (Get-FileHash -LiteralPath $mSource.FullName -Algorithm SHA256).Hash
}
$matrixByName = @{}
foreach ($scenario in $matrix.scenarios) { $matrixByName[$scenario.scenario] = $scenario }
$caseNames = [System.Collections.Generic.List[string]]::new()
foreach ($sequence in $operatorCases.sequences) { foreach ($case in $sequence.cases) { $caseNames.Add($case) } }
foreach ($scenario in $matrix.scenarios) { if (-not $caseNames.Contains($scenario.scenario)) { $caseNames.Add($scenario.scenario) } }

try {
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
    }
    catch {
        foreach ($case in $caseNames) { Add-NotRunResult $case "Microsoft 365 Excel Desktop COM is unavailable on this machine." }
    }
    if ($null -ne $excel) {
        $caseIndex = 0
        foreach ($scenarioName in $caseNames) {
            $caseIndex++
            $scenario = $matrixByName[$scenarioName]
            $scenarioData = Join-Path (Join-Path $scenarioRoot $scenarioName) ([string]$scenario.input + "")
            if (-not (Test-Path -LiteralPath $scenarioData -PathType Container)) { Add-NotRunResult $scenarioName "Scenario source folder is unavailable."; continue }
            $caseRoot = Join-Path $runRoot ("{0:D2}-{1}" -f $caseIndex, $scenarioName)
            $sourceCopy = Join-Path $caseRoot "source"
            $workbookCopy = Join-Path $caseRoot "ETLens_D3a_operator.xlsx"
            New-Item -ItemType Directory -Path $sourceCopy -Force | Out-Null
            foreach ($sourceFile in Get-ChildItem -LiteralPath $scenarioData -Force) { Copy-Item -LiteralPath $sourceFile.FullName -Destination $sourceCopy -Recurse -Force }
            Copy-Item -LiteralPath $template -Destination $workbookCopy -Force
            $book = $null
            try {
                $book = $excel.Workbooks.Open($workbookCopy)
                Set-SourceFolder $book $sourceCopy
                Set-ForegroundRefresh $book
                $book.RefreshAll()
                Wait-ForRefresh $book $TimeoutSeconds
                $records = @(Read-SnapshotRecords $book)
                $kpiExpected = $null
                if ($kpiOracle.scenarios.psobject.Properties.Name -contains $scenarioName) { $kpiExpected = $kpiOracle.scenarios.$scenarioName }
                $check = Assert-Snapshot $records $scenario $kpiExpected
                $results.Add([ordered]@{ RunIndex = $caseIndex; Scenario = $scenarioName; NativeStatus = $check.Status; ActualStatus = $check.ActualStatus; FactRows = $check.FactRows; AggregateRows = $check.AggregateRows; SnapshotId = $check.SnapshotId; EvaluationTimestampUtc = $check.EvaluationTimestampUtc; ErrorCodes = $check.ErrorCodes; WarningCodes = $check.WarningCodes; InfoCodes = $check.InfoCodes })
            }
            catch {
                $results.Add([ordered]@{ RunIndex = $caseIndex; Scenario = $scenarioName; NativeStatus = "FAIL"; Reason = $_.Exception.Message })
            }
            finally {
                if ($null -ne $book) { try { $book.Close($false) } catch { }; Release-ComObject $book }
            }
        }
    }
}
finally {
    if ($null -ne $excel) { try { $excel.Quit() } catch { }; Release-ComObject $excel }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

$summary = [ordered]@{
    Tool = "run_d3a_native_validation.ps1"
    RepositorySha = (git -C $repo rev-parse HEAD 2>$null)
    ExcelEnvironment = if ($null -eq $excel) { "COM unavailable" } else { "Microsoft 365 Excel Desktop COM" }
    MSourceSHA256 = $mSourceHashes
    NativeStatus = if (@($results | Where-Object { $_.NativeStatus -eq "FAIL" }).Count -gt 0) { "FAIL" } elseif (@($results | Where-Object { $_.NativeStatus -eq "NOT RUN" }).Count -gt 0) { "NOT RUN" } else { "PASS" }
    Results = $results
    AdditionalCases = $operatorCases.additional_cases
}
$summary | ConvertTo-Json -Depth 20 | Set-Content -LiteralPath (Join-Path $runRoot "d3a-native-validation.json") -Encoding UTF8
$results | Export-Csv -LiteralPath (Join-Path $runRoot "d3a-native-validation.csv") -NoTypeInformation -Encoding UTF8
Write-Output ("Evidence written to private output directory: " + $runRoot)
if ($summary.NativeStatus -eq "FAIL") { exit 2 }
if ($summary.NativeStatus -eq "NOT RUN") { exit 3 }
exit 0

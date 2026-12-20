[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$WorkbookTemplate,

    [string]$RepositoryRoot = (Join-Path $PSScriptRoot ".."),

    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$OutputDirectory,

    # This is only an observation window after RefreshAll returns. It is not a
    # hard timeout for a blocking Excel call and never kills any process.
    [ValidateRange(30, 3600)]
    [int]$RefreshObservationSeconds = 300
)

# D3a native operator harness. Run this only on Windows with Microsoft 365
# Excel Desktop. Every source and workbook is a copy under the private output
# directory; the repository and D2 baseline are never modified. S27 is tested
# through the production M discovery path when Excel is available.
$ErrorActionPreference = "Stop"
$excel = $null
$results = [System.Collections.Generic.List[object]]::new()
$module = Import-Module (Join-Path $PSScriptRoot "D3aNativeValidation.psm1") -Force -PassThru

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

function Assert-NewPath {
    param([string]$Path, [string]$Label)
    if (Test-Path -LiteralPath $Path) {
        $item = Get-Item -LiteralPath $Path -Force
        if (($item.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) { throw "$Label is a reparse point." }
        throw "$Label already exists; refusing to overwrite it."
    }
}

function Release-ComObject {
    param([object]$Value)
    if ($null -ne $Value -and [System.Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value)
    }
}

function New-Result {
    param(
        [string]$RunType, [int]$RunIndex, [string]$Scenario, [string]$CaseName,
        [string]$NativeStatus, [string]$ActualStatus, [int]$FactRows, [int]$AggregateRows,
        [string]$SnapshotId, [string]$EvaluationTimestampUtc, [string]$PreviousSnapshotId,
        [object[]]$ErrorCodes, [object[]]$WarningCodes, [object[]]$InfoCodes,
        [string]$Reason, [string]$EvidencePath
    ) {
    return [pscustomobject][ordered]@{
        RunType = $RunType; RunIndex = $RunIndex; Scenario = $Scenario; CaseName = $CaseName
        NativeStatus = $NativeStatus; ActualStatus = $ActualStatus; FactRows = $FactRows; AggregateRows = $AggregateRows
        SnapshotId = $SnapshotId; EvaluationTimestampUtc = $EvaluationTimestampUtc; PreviousSnapshotId = $PreviousSnapshotId
        ErrorCodes = if ($null -eq $ErrorCodes) { "" } else { ($ErrorCodes -join ";") }
        WarningCodes = if ($null -eq $WarningCodes) { "" } else { ($WarningCodes -join ";") }
        InfoCodes = if ($null -eq $InfoCodes) { "" } else { ($InfoCodes -join ";") }
        Reason = $Reason; EvidencePath = $EvidencePath
    }
}

function Add-NotRunResult {
    param([string]$RunType, [int]$RunIndex, [string]$Scenario, [string]$CaseName, [string]$Reason)
    $results.Add((New-Result $RunType $RunIndex $Scenario $CaseName "NOT RUN" "" 0 0 "" "" "" @() @() @() $Reason ""))
}

function Get-ListObject {
    param([object]$Book, [string]$Name)
    foreach ($sheet in $Book.Worksheets) {
        foreach ($table in $sheet.ListObjects) {
            if ([string]::Equals([string]$table.Name, $Name, [System.StringComparison]::OrdinalIgnoreCase)) { return $table }
        }
    }
    return $null
}

function Set-SourceFolder {
    param([object]$Book, [string]$SourcePath)
    $table = Get-ListObject $Book "cfg_Settings"
    if ($null -eq $table) { throw "cfg_Settings was not found in the prepared workbook." }
    $headers = @(Convert-ComVector $table.HeaderRowRange.Value2)
    $settingColumn = -1; $valueColumn = -1
    for ($column = 0; $column -lt $headers.Count; $column++) {
        if ([string]::Equals([string]$headers[$column], "Setting", [System.StringComparison]::OrdinalIgnoreCase)) { $settingColumn = $column + 1 }
        if ([string]::Equals([string]$headers[$column], "Value", [System.StringComparison]::OrdinalIgnoreCase)) { $valueColumn = $column + 1 }
    }
    if ($settingColumn -lt 1 -or $valueColumn -lt 1) { throw "cfg_Settings has no Setting/Value columns." }
    $body = $table.DataBodyRange
    for ($row = 1; $row -le $body.Rows.Count; $row++) {
        if ([string]$body.Cells.Item($row, $settingColumn).Value2 -eq "SourceFolder") {
            $body.Cells.Item($row, $valueColumn).NumberFormat = "@"
            $body.Cells.Item($row, $valueColumn).Value2 = [string]$SourcePath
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

function Assert-QueryFormulas {
    param([object]$Book, [object]$Manifest, [string]$Directory)
    $queries = @($Book.Queries)
    if ($queries.Count -ne @($Manifest.query_order).Count) { throw "Unexpected query count in workbook copy." }
    foreach ($entry in $Manifest.query_order) {
        $queryPath = Join-Path $Directory $entry.file
        $expectedFormula = Get-Content -LiteralPath $queryPath -Raw -Encoding UTF8
        $actualFormula = [string]$Book.Queries.Item($entry.name).Formula
        if ($actualFormula -ne $expectedFormula) { throw "Workbook.Queries.Formula mismatch for $($entry.name)." }
    }
}

function Assert-PhysicalLoadPlan {
    param([object]$Book)
    $snapshotTables = @()
    foreach ($sheet in $Book.Worksheets) {
        foreach ($table in $sheet.ListObjects) {
            if ([string]::Equals([string]$table.Name, "tbl_fact_Operations", [System.StringComparison]::OrdinalIgnoreCase) -or
                [string]::Equals([string]$table.Name, "fact_Operations", [System.StringComparison]::OrdinalIgnoreCase)) {
                $snapshotTables += $table
            }
        }
    }
    if ($snapshotTables.Count -ne 1) { throw "Expected exactly one physical fact_Operations table; found $($snapshotTables.Count)." }
    $factConnections = @($Book.Connections | Where-Object { [string]$_.Name -match "fact_Operations" })
    if ($factConnections.Count -ne 1) { throw "Expected exactly one fact_Operations connection; found $($factConnections.Count)." }
    try { $factConnections[0].OLEDBConnection.BackgroundQuery = $false } catch { }
}

function Wait-ForRefreshObservation {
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
        if (-not $refreshing) { return }
        Start-Sleep -Seconds 1
    } while ([DateTime]::UtcNow -lt $deadline)
    throw "Refresh observation window ended while Excel still reported refreshing. This is not a hard timeout; follow the safe operator interruption/recovery procedure."
}

function Read-SnapshotRecords {
    param([object]$Book)
    $table = Get-ListObject $Book "tbl_fact_Operations"
    if ($null -eq $table) { $table = Get-ListObject $Book "fact_Operations" }
    if ($null -eq $table) { throw "The loaded fact_Operations table was not found." }
    $headers = @(Convert-ComVector $table.HeaderRowRange.Value2)
    $body = $table.DataBodyRange
    if ($null -eq $body -or $body.Rows.Count -eq 0) { throw "The snapshot table has no rows." }
    $records = [System.Collections.Generic.List[object]]::new()
    for ($row = 1; $row -le $body.Rows.Count; $row++) {
        $record = [ordered]@{}
        for ($column = 0; $column -lt $headers.Count; $column++) { $record[[string]$headers[$column]] = $body.Cells.Item($row, $column + 1).Value2 }
        if ($record.Contains("WeekStart")) { $record["WeekStart"] = Normalize-ExcelDate $record["WeekStart"] ([bool]$Book.Date1904) }
        $records.Add([pscustomobject]$record)
    }
    return @($records)
}

function Copy-SafeScenarioSource {
    param([string]$SourceDirectory, [string]$DestinationDirectory, [bool]$MustExist = $true)
    if ($MustExist -and -not (Test-Path -LiteralPath $SourceDirectory -PathType Container)) { throw "Scenario source directory is unavailable." }
    if (-not $MustExist) { return $DestinationDirectory }
    $destinationParent = Split-Path -Parent $DestinationDirectory
    if (-not (Test-Path -LiteralPath $destinationParent -PathType Container)) { New-Item -ItemType Directory -Path $destinationParent | Out-Null }
    Assert-NewPath $DestinationDirectory "Scenario source evidence directory"
    New-Item -ItemType Directory -Path $DestinationDirectory | Out-Null
    foreach ($entry in Get-ChildItem -LiteralPath $SourceDirectory -Force) {
        Assert-NoReparsePoint $entry.FullName
        $destination = Join-Path $DestinationDirectory $entry.Name
        Assert-NewPath $destination "Copied fixture"
        Copy-Item -LiteralPath $entry.FullName -Destination $destination -Recurse
    }
    return $DestinationDirectory
}

function Copy-WorkbookTemplate {
    param([string]$Template, [string]$Destination)
    Assert-NewPath $Destination "Workbook evidence copy"
    Copy-Item -LiteralPath $Template -Destination $Destination
    Assert-NoReparsePoint $Destination
    return $Destination
}

function Invoke-RefreshCase {
    param(
        [object]$Book, [string]$RunType, [int]$RunIndex, [string]$Scenario, [string]$CaseName,
        [string]$SourceDirectory, [object]$Expected, [object]$Oracle,
        [object]$PreviousIdentity, [int]$ObservationSeconds, [bool]$Date1904, [string]$EvidencePath
    )
    Set-SourceFolder $Book $SourceDirectory
    Set-ForegroundRefresh $Book
    $previousId = if ($null -eq $PreviousIdentity) { "" } else { $PreviousIdentity.SnapshotId }
    try {
        if ($null -ne $PreviousIdentity) { Start-Sleep -Milliseconds 20 }
        $Book.RefreshAll()
        Wait-ForRefreshObservation $Book $ObservationSeconds
        $records = @(Read-SnapshotRecords $Book)
        $check = Assert-Snapshot $records $Expected $Oracle $PreviousIdentity $Date1904
        return [ordered]@{ Result = (New-Result $RunType $RunIndex $Scenario $CaseName $check.Status $check.ActualStatus $check.FactRows $check.AggregateRows $check.SnapshotId $check.EvaluationTimestampUtc $previousId $check.ErrorCodes $check.WarningCodes $check.InfoCodes "" $EvidencePath); Identity = (Get-SnapshotIdentity $records) }
    }
    catch {
        return [ordered]@{ Result = (New-Result $RunType $RunIndex $Scenario $CaseName "FAIL" "" 0 0 "" "" $previousId @() @() @() $_.Exception.Message $EvidencePath); Identity = $null }
    }
}

function Add-ResultAndReturn {
    param([object]$Outcome)
    $results.Add($Outcome.Result)
    return $Outcome.Identity
}

$repo = Normalize-DirectoryPath $RepositoryRoot
$output = Normalize-DirectoryPath $OutputDirectory
$template = [System.IO.Path]::GetFullPath($WorkbookTemplate)
if (-not (Test-Path -LiteralPath $repo -PathType Container)) { throw "RepositoryRoot does not exist." }
if (-not (Test-Path -LiteralPath $template -PathType Leaf)) { throw "WorkbookTemplate does not exist." }
Assert-NoReparsePoint $repo
Assert-NoReparsePoint $template
if ((Test-PathWithin $output $repo)) { throw "OutputDirectory must be outside the repository checkout." }
Assert-NewPath $output "OutputDirectory"
$outputParent = Split-Path -Parent $output
Assert-NoReparsePoint $outputParent
if (-not (Test-Path -LiteralPath $outputParent -PathType Container)) { New-Item -ItemType Directory -Path $outputParent | Out-Null }

$scenarioRoot = Join-Path $repo "scenarios"
Assert-NoReparsePoint $scenarioRoot
foreach ($fixture in Get-ChildItem -LiteralPath $scenarioRoot -Recurse -Force) { Assert-NoReparsePoint $fixture.FullName }
$matrixPath = Join-Path $repo "tests\d3a_scenario_matrix.json"
$oraclePath = Join-Path $repo "tests\d3a_native_kpi_oracle.json"
$operatorCasesPath = Join-Path $repo "tests\d3a_operator_cases.json"
foreach ($requiredPath in @($matrixPath, $oraclePath, $operatorCasesPath)) { Assert-NoReparsePoint $requiredPath }
New-Item -ItemType Directory -Path $output | Out-Null
$runRoot = Join-Path $output ("D3a-native-" + [DateTime]::UtcNow.ToString("yyyyMMddTHHmmssZ"))
New-Item -ItemType Directory -Path $runRoot | Out-Null
$matrix = Get-Content -LiteralPath $matrixPath -Raw -Encoding UTF8 | ConvertFrom-Json
$kpiOracle = Get-Content -LiteralPath $oraclePath -Raw -Encoding UTF8 | ConvertFrom-Json
$operatorCases = Get-Content -LiteralPath $operatorCasesPath -Raw -Encoding UTF8 | ConvertFrom-Json
$manifest = Get-Content -LiteralPath (Join-Path $repo "power-query\manifest.json") -Raw -Encoding UTF8 | ConvertFrom-Json
$mSourceHashes = [ordered]@{}
foreach ($mSource in Get-ChildItem -LiteralPath (Join-Path $repo "power-query") -Filter "*.m" -File | Sort-Object Name) { $mSourceHashes[$mSource.Name] = (Get-FileHash -LiteralPath $mSource.FullName -Algorithm SHA256).Hash }
$matrixByName = @{}
foreach ($scenario in $matrix.scenarios) { $matrixByName[$scenario.scenario] = $scenario }
$repoSha = (git -C $repo rev-parse HEAD 2>$null)
$caseIndex = 0
$excelVersion = "COM unavailable"
$windowsVersion = [Environment]::OSVersion.VersionString

try {
    try { $excel = New-Object -ComObject Excel.Application; $excel.Visible = $false; $excel.DisplayAlerts = $false; $excelVersion = [string]$excel.Version }
    catch { $excel = $null }

    if ($null -eq $excel) {
        foreach ($scenario in $matrix.scenarios) { $caseIndex++; Add-NotRunResult "matrix" $caseIndex $scenario.scenario $scenario.scenario "Microsoft 365 Excel Desktop COM is unavailable." }
    }
    else {
        # Required sequence: one workbook and one physical load across all four
        # transitions, including a real recovery after INVALID.
        $sequenceRoot = Join-Path $runRoot "sequence"
        New-Item -ItemType Directory -Path $sequenceRoot | Out-Null
        $sequenceBookPath = Copy-WorkbookTemplate $template (Join-Path $sequenceRoot "ETLens_D3a_sequence.xlsx")
        $sequenceBook = $excel.Workbooks.Open($sequenceBookPath)
        try {
            Assert-QueryFormulas $sequenceBook $manifest (Join-Path $repo "power-query")
            Assert-PhysicalLoadPlan $sequenceBook
            $sequence = @("S01-baseline", "S02-update", "S03-missing-expected-file", "S01-baseline")
            $previous = $null; $sequenceIndex = 0
            foreach ($scenarioName in $sequence) {
                $sequenceIndex++; $scenario = $matrixByName[$scenarioName]
                $sourceDirectory = Copy-SafeScenarioSource (Join-Path (Join-Path $scenarioRoot $scenarioName) "data") (Join-Path $runRoot ("sequence\{0:D2}-{1}\source" -f $sequenceIndex, $scenarioName))
                $oracle = $kpiOracle.scenarios.$scenarioName
                $outcome = Invoke-RefreshCase $sequenceBook "sequence" $sequenceIndex $scenarioName ("sequence-{0:D2}" -f $sequenceIndex) $sourceDirectory $scenario $oracle $previous $RefreshObservationSeconds ([bool]$sequenceBook.Date1904) $runRoot
                $previous = Add-ResultAndReturn $outcome
            }
        }
        finally { try { $sequenceBook.Close($false) } catch { }; Release-ComObject $sequenceBook }

        # Every matrix scenario also gets an isolated workbook evidence copy.
        foreach ($scenario in $matrix.scenarios) {
            $caseIndex++; $scenarioName = [string]$scenario.scenario
            $matrixRoot = Join-Path $runRoot "matrix"
            if (-not (Test-Path -LiteralPath $matrixRoot -PathType Container)) { New-Item -ItemType Directory -Path $matrixRoot | Out-Null }
            $caseRoot = Join-Path $matrixRoot ("{0:D2}-{1}" -f $caseIndex, $scenarioName)
            New-Item -ItemType Directory -Path $caseRoot | Out-Null
            $bookPath = Copy-WorkbookTemplate $template (Join-Path $caseRoot "ETLens_D3a_matrix.xlsx")
            $book = $null
            try {
                $book = $excel.Workbooks.Open($bookPath)
                Assert-QueryFormulas $book $manifest (Join-Path $repo "power-query")
                Assert-PhysicalLoadPlan $book
                $mustExist = $scenarioName -ne "S22-invalid-folder-configuration"
                $sourceDirectory = if ($mustExist) { Copy-SafeScenarioSource (Join-Path (Join-Path $scenarioRoot $scenarioName) "data") (Join-Path $caseRoot "source") } else { Join-Path $caseRoot "intentionally-missing-source" }
                $oracle = $kpiOracle.scenarios.$scenarioName
                $outcome = Invoke-RefreshCase $book "matrix" $caseIndex $scenarioName $scenarioName $sourceDirectory $scenario $oracle $null $RefreshObservationSeconds ([bool]$book.Date1904) $caseRoot
                [void](Add-ResultAndReturn $outcome)
            }
            catch { $results.Add((New-Result "matrix" $caseIndex $scenarioName $scenarioName "FAIL" "" 0 0 "" "" "" @() @() @() $_.Exception.Message $caseRoot)) }
            finally { if ($null -ne $book) { try { $book.Close($false) } catch { }; Release-ComObject $book } }
        }

        # Relocation and repeated refresh run on one workbook/load.
        $additionalRoot = Join-Path $runRoot "additional"
        New-Item -ItemType Directory -Path $additionalRoot | Out-Null
        $additionalBookPath = Copy-WorkbookTemplate $template (Join-Path $additionalRoot "ETLens_D3a_additional.xlsx")
        $additionalBook = $excel.Workbooks.Open($additionalBookPath)
        try {
            Assert-QueryFormulas $additionalBook $manifest (Join-Path $repo "power-query")
            Assert-PhysicalLoadPlan $additionalBook
            $relocated = Copy-SafeScenarioSource (Join-Path (Join-Path $scenarioRoot "S01-baseline") "data") (Join-Path $additionalRoot "relocated-source")
            $relocationScenario = $matrixByName["S01-baseline"]
            $identity = $null
            $relocationOutcome = Invoke-RefreshCase $additionalBook "additional" 1 "S01-baseline" "relocated-source" $relocated $relocationScenario $kpiOracle.scenarios."S01-baseline" $identity $RefreshObservationSeconds ([bool]$additionalBook.Date1904) $additionalRoot
            $identity = Add-ResultAndReturn $relocationOutcome
            $repeatOutcome = Invoke-RefreshCase $additionalBook "additional" 2 "S01-baseline" "repeated-refresh" $relocated $relocationScenario $kpiOracle.scenarios."S01-baseline" $identity $RefreshObservationSeconds ([bool]$additionalBook.Date1904) $additionalRoot
            [void](Add-ResultAndReturn $repeatOutcome)
        }
        finally { try { $additionalBook.Close($false) } catch { }; Release-ComObject $additionalBook }
    }
}
finally {
    if ($null -ne $excel) { try { $excel.Quit() } catch { }; Release-ComObject $excel }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

# Controlled interruption is intentionally a manual operator case: an Excel
# cancel dialog cannot be safely automated without owning the user's session.
$results.Add((New-Result "manual" 1 "" "controlled-interruption-and-recovery" "NOT RUN" "" 0 0 "" "" "" @() @() @() "Manual: cancel only the harness-created foreground refresh, record cache behavior, then run invalid -> baseline recovery. Never terminate Excel processes." $runRoot))
$results.Add((New-Result "manual" 2 "S27-case-inspection" "S27-native-discovery" "NOT RUN" "" 0 0 "" "" "" @() @() @() "Native S27 result is available from the matrix run when Excel executes; this case requires operator inspection of the production discovery function and synthetic collision evidence." $runRoot))

$notRunCount = @($results | Where-Object { $_.NativeStatus -eq "NOT RUN" }).Count
$failCount = @($results | Where-Object { $_.NativeStatus -eq "FAIL" }).Count
$summary = [ordered]@{
    Tool = "run_d3a_native_validation.ps1"
    RepositorySha = $repoSha
    ExcelVersion = $excelVersion
    WindowsVersion = $windowsVersion
    MSourceSHA256 = $mSourceHashes
    NativeStatus = if ($failCount -gt 0) { "FAIL" } elseif ($notRunCount -gt 0) { "NOT RUN" } else { "PASS" }
    MandatoryManualCases = @("controlled-interruption-and-recovery", "S27-native-discovery")
    Results = @($results)
}
$jsonPath = Join-Path $runRoot "d3a-native-validation.json"
$csvPath = Join-Path $runRoot "d3a-native-validation.csv"
$summary | ConvertTo-Json -Depth 30 | Set-Content -LiteralPath $jsonPath -Encoding UTF8
@($results) | Export-Csv -LiteralPath $csvPath -NoTypeInformation -Encoding UTF8
Write-Output ("Evidence written to private output directory: " + $runRoot)
if ($summary.NativeStatus -eq "FAIL") { exit 2 }
if ($summary.NativeStatus -eq "NOT RUN") { exit 3 }
exit 0

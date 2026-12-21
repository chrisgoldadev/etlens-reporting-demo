[CmdletBinding()]
param(
    [string]$RepositoryRoot = (Join-Path $PSScriptRoot ".."),
    [string]$OutputPath
)

# COM-free contract tests for the same validator used by the native harness.
# These tests deliberately mutate loaded-record objects and require FAIL from
# the validator for stale identity, dates, codes, counts, ratios and nulls.
$ErrorActionPreference = "Stop"
Import-Module (Join-Path $PSScriptRoot "D3aNativeValidation.psm1") -Force
$repo = [System.IO.Path]::GetFullPath($RepositoryRoot)
$matrix = Get-Content -LiteralPath (Join-Path $repo "tests\d3a_scenario_matrix.json") -Raw -Encoding UTF8 | ConvertFrom-Json
$oracle = Get-Content -LiteralPath (Join-Path $repo "tests\d3a_native_kpi_oracle.json") -Raw -Encoding UTF8 | ConvertFrom-Json
$matrixByName = @{}
foreach ($scenario in $matrix.scenarios) { $matrixByName[$scenario.scenario] = $scenario }

function New-SnapshotRecords {
    param([string]$ScenarioName)
    $expected = $matrixByName[$ScenarioName]
    $expectedOracle = $oracle.scenarios.$ScenarioName
    $records = [System.Collections.Generic.List[object]]::new()
    $diagnosticCount = @($expected.error_codes).Count + @($expected.warning_codes).Count + @($expected.info_codes).Count
    $sourceRows = @{}
    $records.Add([pscustomobject]@{ RecordType = "STATUS"; SnapshotId = "20261220T120000.000Z"; EvaluationTimestampUtc = "2026-12-20T12:00:00.000Z"; Status = $expected.status; Severity = "INFO"; Code = "REFRESH_STATUS"; FileCount = 3; RowCount = @($expectedOracle.facts).Count; WeekCount = @($expectedOracle.weeks.psobject.Properties).Count; DiagnosticCount = $diagnosticCount; ErrorCount = @($expected.error_codes).Count; WarningCount = @($expected.warning_codes).Count })
    foreach ($fact in $expectedOracle.facts) {
        $plant = [string]$fact.Plant
        if (-not $sourceRows.ContainsKey($plant)) { $sourceRows[$plant] = 0 }
        $sourceRows[$plant]++
        $records.Add([pscustomobject]@{ RecordType = "FACT"; SnapshotId = "20261220T120000.000Z"; EvaluationTimestampUtc = "2026-12-20T12:00:00.000Z"; Status = $expected.status; SourceFile = "plant-$($plant.ToLowerInvariant()).xlsx"; SourceRow = $sourceRows[$plant]; WeekStart = $fact.WeekStart; Plant = $fact.Plant; PlannedUnits = $fact.PlannedUnits; ProducedUnits = $fact.ProducedUnits; ScrapUnits = $fact.ScrapUnits; GoodUnits = $fact.GoodUnits })
    }
    foreach ($weekProperty in $expectedOracle.weeks.psobject.Properties) {
        foreach ($scopeProperty in $weekProperty.Value.psobject.Properties) {
            $v = $scopeProperty.Value
            $records.Add([pscustomobject]@{ RecordType = "AGGREGATE"; SnapshotId = "20261220T120000.000Z"; EvaluationTimestampUtc = "2026-12-20T12:00:00.000Z"; Status = $expected.status; WeekStart = $weekProperty.Name; MetricScope = $scopeProperty.Name; PlannedTotal = $v.planned; ProducedTotal = $v.produced; ScrapTotal = $v.scrap; GoodTotal = $v.good; Attainment = $v.attainment; ScrapRate = $v.scrap_rate })
        }
    }
    foreach ($code in $expected.error_codes) { $records.Add([pscustomobject]@{ RecordType = "DIAGNOSTIC"; SnapshotId = "20261220T120000.000Z"; EvaluationTimestampUtc = "2026-12-20T12:00:00.000Z"; Status = $expected.status; Severity = "ERROR"; Code = $code }) }
    foreach ($code in $expected.warning_codes) { $records.Add([pscustomobject]@{ RecordType = "DIAGNOSTIC"; SnapshotId = "20261220T120000.000Z"; EvaluationTimestampUtc = "2026-12-20T12:00:00.000Z"; Status = $expected.status; Severity = "WARNING"; Code = $code }) }
    foreach ($code in $expected.info_codes) { $records.Add([pscustomobject]@{ RecordType = "DIAGNOSTIC"; SnapshotId = "20261220T120000.000Z"; EvaluationTimestampUtc = "2026-12-20T12:00:00.000Z"; Status = $expected.status; Severity = "INFO"; Code = $code }) }
    return @($records)
}

function Expect-Fail {
    param([string]$Name, [scriptblock]$Action)
    try { & $Action; return [pscustomobject]@{ Case = $Name; Status = "FAIL"; Reason = "Validator unexpectedly accepted the mutation." } }
    catch { return [pscustomobject]@{ Case = $Name; Status = "PASS"; Reason = $_.Exception.Message } }
}

$cases = [System.Collections.Generic.List[object]]::new()
$good = New-SnapshotRecords "S01-baseline"
$gateSelfTestStatus = "PASS"
$gateSelfTestReason = "Invoke-GateStep propagated named parameters to a child script and preserved exit code 0."
$gateSelfTestOutput = Join-Path ([System.IO.Path]::GetTempPath()) ("etlens-d3-gate-selftest-output-" + [guid]::NewGuid().ToString("N"))
try {
    & pwsh -NoLogo -NoProfile -NonInteractive -File (Join-Path $repo "scripts\run_d3a_d3_operator_gate.ps1") `
        -SelfTest -WorkbookTemplate $PSCommandPath -RepositoryRoot $repo -OutputDirectory $gateSelfTestOutput
    $gateSelfTestExit = $LASTEXITCODE
    if ($gateSelfTestExit -ne 0) { throw "run_d3a_d3_operator_gate.ps1 -SelfTest exited with code $gateSelfTestExit." }
}
catch {
    $gateSelfTestStatus = "FAIL"
    $gateSelfTestReason = $_.Exception.Message
}
finally {
    Remove-Item -LiteralPath $gateSelfTestOutput -Recurse -Force -ErrorAction SilentlyContinue
}
$cases.Add([pscustomobject]@{ Case = "named-parameter-child-invocation"; Status = $gateSelfTestStatus; Reason = $gateSelfTestReason })
$jsonCsvStatus = "PASS"
$jsonCsvReason = "JSON and CSV preserved the same snapshot identity and validation result."
$jsonCsvRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("etlens-json-csv-" + [guid]::NewGuid().ToString("N"))
try {
    New-Item -ItemType Directory -Path $jsonCsvRoot | Out-Null
    $snapshotColumns = @("RecordType", "SnapshotId", "EvaluationTimestampUtc", "Status", "Severity", "Code", "SourceFile", "SourceRow", "Plant", "WeekStart", "PlannedUnits", "ProducedUnits", "ScrapUnits", "GoodUnits", "MetricScope", "PlannedTotal", "ProducedTotal", "ScrapTotal", "GoodTotal", "Attainment", "ScrapRate", "FileCount", "RowCount", "WeekCount", "DiagnosticCount", "ErrorCount", "WarningCount")
    $uniformGood = @($good | ForEach-Object {
        $row = [ordered]@{}
        foreach ($column in $snapshotColumns) { $row[$column] = Get-RecordValue $_ $column }
        [pscustomobject]$row
    })
    $jsonPath = Join-Path $jsonCsvRoot "snapshot.json"
    $csvPath = Join-Path $jsonCsvRoot "snapshot.csv"
    $uniformGood | ConvertTo-Json -Depth 20 | Set-Content -LiteralPath $jsonPath -Encoding UTF8
    $uniformGood | Export-Csv -LiteralPath $csvPath -NoTypeInformation -Encoding UTF8
    $jsonRecords = @(ConvertFrom-JsonPreservingDates (Get-Content -LiteralPath $jsonPath -Raw -Encoding UTF8))
    $csvRecords = @(Import-Csv -LiteralPath $csvPath)
    $jsonCheck = Assert-Snapshot $jsonRecords $matrixByName["S01-baseline"] $oracle.scenarios."S01-baseline"
    $csvCheck = Assert-Snapshot $csvRecords $matrixByName["S01-baseline"] $oracle.scenarios."S01-baseline"
    $jsonTimestamp = Get-RecordValue ($jsonRecords | Select-Object -First 1) "EvaluationTimestampUtc"
    if ($jsonTimestamp -isnot [string]) { throw "JSON timestamp was automatically converted from its original string representation." }
    $dateKindAvailable = (Get-Command ConvertFrom-Json -CommandType Cmdlet).Parameters.ContainsKey("DateKind")
    $jsonCsvReason = "JSON and CSV preserved the same snapshot identity and validation result; PowerShell=$($PSVersionTable.PSVersion); DateKindParameter=$dateKindAvailable."
    if ($jsonCheck.SnapshotId -ne $csvCheck.SnapshotId -or
        $jsonCheck.EvaluationTimestampUtc -ne $csvCheck.EvaluationTimestampUtc -or
        $jsonCheck.FactRows -ne $csvCheck.FactRows -or
        $jsonCheck.AggregateRows -ne $csvCheck.AggregateRows -or
        $jsonCheck.ActualStatus -ne $csvCheck.ActualStatus) {
        throw "JSON and CSV snapshot validation results differ."
    }
}
catch {
    $jsonCsvStatus = "FAIL"
    $jsonCsvReason = $_.Exception.Message
}
finally {
    Remove-Item -LiteralPath $jsonCsvRoot -Recurse -Force -ErrorAction SilentlyContinue
}
$cases.Add([pscustomobject]@{ Case = "json-csv-timestamp-consistency"; Status = $jsonCsvStatus; Reason = $jsonCsvReason })
$baselineStatus = "PASS"
try { Assert-Snapshot $good $matrixByName["S01-baseline"] $oracle.scenarios."S01-baseline" } catch { $baselineStatus = "FAIL" }
$cases.Add([pscustomobject]@{ Case = "valid-baseline"; Status = $baselineStatus; Reason = "Independent baseline oracle." })
$cases.Add((Expect-Fail "mutated-attainment" { $r = New-SnapshotRecords "S01-baseline"; ($r | Where-Object RecordType -eq "AGGREGATE" | Select-Object -First 1).Attainment += 0.01; Assert-Snapshot $r $matrixByName["S01-baseline"] $oracle.scenarios."S01-baseline" }))
$cases.Add((Expect-Fail "null-versus-zero" { $r = New-SnapshotRecords "S09A-zero-plan-plant"; $a = $r | Where-Object { $_.RecordType -eq "AGGREGATE" -and $_.MetricScope -eq "A" } | Select-Object -First 1; $a.Attainment = 0; Assert-Snapshot $r $matrixByName["S09A-zero-plan-plant"] $oracle.scenarios."S09A-zero-plan-plant" }))
$cases.Add((Expect-Fail "old-snapshot-id" { $r = New-SnapshotRecords "S01-baseline"; Assert-Snapshot $r $matrixByName["S01-baseline"] $oracle.scenarios."S01-baseline" ([pscustomobject]@{ SnapshotId = "20261220T120000.000Z"; EvaluationTimestampUtc = "2026-12-20T12:00:00.000Z" }) }))
$cases.Add((Expect-Fail "invalid-date" { $r = New-SnapshotRecords "S01-baseline"; ($r | Where-Object RecordType -eq "FACT" | Select-Object -First 1).WeekStart = "not-a-date"; Assert-Snapshot $r $matrixByName["S01-baseline"] $oracle.scenarios."S01-baseline" }))
$cases.Add((Expect-Fail "missing-scenario-oracle" { Assert-Snapshot $good $matrixByName["S01-baseline"] $null }))
$cases.Add((Expect-Fail "wrong-diagnostic-code" { $r = New-SnapshotRecords "S01-baseline"; $r += [pscustomobject]@{ RecordType = "DIAGNOSTIC"; Severity = "ERROR"; Code = "UNEXPECTED"; SnapshotId = "20261220T120000.000Z"; EvaluationTimestampUtc = "2026-12-20T12:00:00.000Z" }; Assert-Snapshot $r $matrixByName["S01-baseline"] $oracle.scenarios."S01-baseline" }))
$cases.Add((Expect-Fail "wrong-count" { $r = New-SnapshotRecords "S01-baseline"; $r = @($r | Where-Object { $_.RecordType -ne "FACT" -or $_.Plant -ne "C" }); Assert-Snapshot $r $matrixByName["S01-baseline"] $oracle.scenarios."S01-baseline" }))
$cases.Add((Expect-Fail "empty-snapshot-id" { $r = New-SnapshotRecords "S01-baseline"; ($r | Select-Object -First 1).SnapshotId = ""; Assert-Snapshot $r $matrixByName["S01-baseline"] $oracle.scenarios."S01-baseline" }))
$cases.Add((Expect-Fail "unchanged-timestamp" {
    $r = New-SnapshotRecords "S01-baseline"
    $previous = [pscustomobject]@{
        SnapshotId = "different"
        EvaluationTimestampUtc = "2026-12-20T12:00:00.000Z"
        TimestampUtc = [datetimeoffset]"2026-12-20T12:00:00Z"
    }
    Assert-Snapshot $r $matrixByName["S01-baseline"] $oracle.scenarios."S01-baseline" $previous
}))
$cases.Add((Expect-Fail "non-finite-ratio" { $r = New-SnapshotRecords "S01-baseline"; ($r | Where-Object RecordType -eq "AGGREGATE" | Select-Object -First 1).Attainment = [double]::NaN; Assert-Snapshot $r $matrixByName["S01-baseline"] $oracle.scenarios."S01-baseline" }))
$cases.Add((Expect-Fail "null-count" { $r = New-SnapshotRecords "S01-baseline"; ($r | Where-Object RecordType -eq "STATUS").FileCount = $null; Assert-Snapshot $r $matrixByName["S01-baseline"] $oracle.scenarios."S01-baseline" }))
$cases.Add((Expect-Fail "fractional-count" { $r = New-SnapshotRecords "S01-baseline"; ($r | Where-Object RecordType -eq "STATUS").RowCount = 1.5; Assert-Snapshot $r $matrixByName["S01-baseline"] $oracle.scenarios."S01-baseline" }))
$cases.Add((Expect-Fail "fractional-fact-units" { $r = New-SnapshotRecords "S01-baseline"; ($r | Where-Object RecordType -eq "FACT" | Select-Object -First 1).ProducedUnits = 950.5; Assert-Snapshot $r $matrixByName["S01-baseline"] $oracle.scenarios."S01-baseline" }))
$cases.Add((Expect-Fail "source-row-lineage" { $r = New-SnapshotRecords "S01-baseline"; ($r | Where-Object RecordType -eq "FACT" | Select-Object -First 1) | Add-Member -NotePropertyName SourceRow -NotePropertyValue 0 -Force; Assert-Snapshot $r $matrixByName["S01-baseline"] $oracle.scenarios."S01-baseline" }))
$cases.Add((Expect-Fail "unknown-record-type" { $r = New-SnapshotRecords "S01-baseline"; $r += [pscustomobject]@{ RecordType = "OTHER"; SnapshotId = "20261220T120000.000Z"; EvaluationTimestampUtc = "2026-12-20T12:00:00.000Z" }; Assert-Snapshot $r $matrixByName["S01-baseline"] $oracle.scenarios."S01-baseline" }))
$invalidRowCount = New-SnapshotRecords "S04-duplicate-business-key"
($invalidRowCount | Where-Object RecordType -eq "STATUS").RowCount = 12
$invalidRowCountCheck = "PASS"
try { Assert-Snapshot $invalidRowCount $matrixByName["S04-duplicate-business-key"] $null } catch { $invalidRowCountCheck = "FAIL" }
$cases.Add([pscustomobject]@{ Case = "invalid-status-row-count-is-not-published-fact-count"; Status = $invalidRowCountCheck; Reason = "INVALID may report evaluated source rows while publishing zero FACT rows." })
$zeroBased = [Array]::CreateInstance([object], @((1), (3)), @(0, 0))
$zeroBased.SetValue("A", 0, 0); $zeroBased.SetValue("B", 0, 1); $zeroBased.SetValue("C", 0, 2)
$oneBased = [Array]::CreateInstance([object], @((1), (3)), @(1, 1))
$oneBased.SetValue("A", 1, 1); $oneBased.SetValue("B", 1, 2); $oneBased.SetValue("C", 1, 3)
$arrayStatus = if ((@(Convert-ComVector $zeroBased) -join ",") -eq "A,B,C" -and (@(Convert-ComVector $oneBased) -join ",") -eq "A,B,C") { "PASS" } else { "FAIL" }
$cases.Add([pscustomobject]@{ Case = "com-array-lower-bounds"; Status = $arrayStatus; Reason = "SAFEARRAY lower bounds 0 and 1 preserve order." })

if ([string]::IsNullOrWhiteSpace($OutputPath)) { $OutputPath = Join-Path $repo "operator-evidence\d3a-harness-contract-tests.json" }
$parent = Split-Path -Parent $OutputPath
if (-not (Test-Path -LiteralPath $parent -PathType Container)) { New-Item -ItemType Directory -Path $parent | Out-Null }
$cases | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $OutputPath -Encoding UTF8
if (@($cases | Where-Object Status -ne "PASS").Count -gt 0) { exit 2 }
Write-Output ("Harness contract tests PASS: " + $OutputPath)
exit 0

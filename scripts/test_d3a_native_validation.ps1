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
    $records.Add([pscustomobject]@{ RecordType = "STATUS"; SnapshotId = "20261220T120000.000Z"; EvaluationTimestampUtc = "2026-12-20T12:00:00.000Z"; Status = $expected.status; Severity = "INFO"; Code = "REFRESH_STATUS" })
    foreach ($fact in $expectedOracle.facts) {
        $records.Add([pscustomobject]@{ RecordType = "FACT"; SnapshotId = "20261220T120000.000Z"; EvaluationTimestampUtc = "2026-12-20T12:00:00.000Z"; Status = $expected.status; SourceFile = "plant-$(([string]$fact.Plant).ToLowerInvariant()).xlsx"; WeekStart = $fact.WeekStart; Plant = $fact.Plant; PlannedUnits = $fact.PlannedUnits; ProducedUnits = $fact.ProducedUnits; ScrapUnits = $fact.ScrapUnits; GoodUnits = $fact.GoodUnits })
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

if ([string]::IsNullOrWhiteSpace($OutputPath)) { $OutputPath = Join-Path $repo "operator-evidence\d3a-harness-contract-tests.json" }
$parent = Split-Path -Parent $OutputPath
if (-not (Test-Path -LiteralPath $parent -PathType Container)) { New-Item -ItemType Directory -Path $parent | Out-Null }
$cases | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $OutputPath -Encoding UTF8
if (@($cases | Where-Object Status -ne "PASS").Count -gt 0) { exit 2 }
Write-Output ("Harness contract tests PASS: " + $OutputPath)
exit 0

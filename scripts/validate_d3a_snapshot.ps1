[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$SnapshotPath,

    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$ScenarioName,

    [string]$RepositoryRoot = (Join-Path $PSScriptRoot ".."),
    [bool]$Date1904 = $false,
    [string]$OutputPath
)

# Revalidate a saved JSON/CSV snapshot without Excel Desktop or COM. This is
# a local evidence tool; it never changes the snapshot or repository inputs.
$ErrorActionPreference = "Stop"
$repo = [System.IO.Path]::GetFullPath($RepositoryRoot)
$snapshot = [System.IO.Path]::GetFullPath($SnapshotPath)
if (-not (Test-Path -LiteralPath $repo -PathType Container)) { throw "RepositoryRoot does not exist." }
if (-not (Test-Path -LiteralPath $snapshot -PathType Leaf)) { throw "SnapshotPath does not exist." }

Import-Module (Join-Path $PSScriptRoot "D3aNativeValidation.psm1") -Force
$matrix = Get-Content -LiteralPath (Join-Path $repo "tests\d3a_scenario_matrix.json") -Raw -Encoding UTF8 | ConvertFrom-Json
$oracle = Get-Content -LiteralPath (Join-Path $repo "tests\d3a_native_kpi_oracle.json") -Raw -Encoding UTF8 | ConvertFrom-Json
$expected = @($matrix.scenarios | Where-Object { $_.scenario -eq $ScenarioName }) | Select-Object -First 1
if ($null -eq $expected) { throw "Unknown scenario name '$ScenarioName'." }
$kpiExpected = $oracle.scenarios.$ScenarioName

if ([System.IO.Path]::GetExtension($snapshot) -ieq ".csv") {
    $records = @(Import-Csv -LiteralPath $snapshot)
}
else {
    $loaded = ConvertFrom-JsonPreservingDates (Get-Content -LiteralPath $snapshot -Raw -Encoding UTF8)
    $hasRecordsProperty = $null -ne $loaded -and $null -ne $loaded.PSObject.Properties["Records"]
    $records = if ($hasRecordsProperty) { @($loaded.Records) } else { @($loaded) }
}

$check = Assert-Snapshot $records $expected $kpiExpected $null $Date1904
$result = [ordered]@{
    Tool = "validate_d3a_snapshot.ps1"
    Scenario = $ScenarioName
    SnapshotPath = $snapshot
    Status = $check.Status
    ActualStatus = $check.ActualStatus
    FactRows = $check.FactRows
    AggregateRows = $check.AggregateRows
    SnapshotId = $check.SnapshotId
    EvaluationTimestampUtc = $check.EvaluationTimestampUtc
    ErrorCodes = $check.ErrorCodes
    WarningCodes = $check.WarningCodes
    InfoCodes = $check.InfoCodes
    NativeExcel = "NOT RUN"
}
if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
    $output = [System.IO.Path]::GetFullPath($OutputPath)
    $parent = Split-Path -Parent $output
    if (-not (Test-Path -LiteralPath $parent -PathType Container)) { New-Item -ItemType Directory -Path $parent | Out-Null }
    $result | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $output -Encoding UTF8
}
$result | ConvertTo-Json -Depth 10
exit 0

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$WorkbookTemplate,

    [string]$RepositoryRoot = (Join-Path $PSScriptRoot ".."),

    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$OutputDirectory,

    # COM-free regression mode for the named-parameter invocation contract.
    [switch]$SelfTest
)

# Short native D3 gate: Windows preflight, fresh S22 INVALID, six isolated
# configuration mutations, and the dedicated S27 discovery test. It does not
# repeat the warning scenarios or the full product matrix.
$ErrorActionPreference = "Stop"
$repo = [System.IO.Path]::GetFullPath($RepositoryRoot)
$output = [System.IO.Path]::GetFullPath($OutputDirectory)
$steps = [System.Collections.Generic.List[object]]::new()
$exitCode = 0
$outputCreated = $false
Import-Module (Join-Path $PSScriptRoot "D3aNativeValidation.psm1") -Force

function Invoke-GateStep {
    param([string]$Name, [string]$ScriptPath, [hashtable]$Parameters)
    & $ScriptPath @Parameters
    $code = $LASTEXITCODE
    $steps.Add([pscustomobject]@{ Name = $Name; Script = $ScriptPath; Parameters = $Parameters.Keys; ExitCode = $code })
    if ($code -ne 0) { throw "Operator step '$Name' exited with code $code." }
}

if ($SelfTest) {
    $selfTestRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("etlens-d3-gate-selftest-" + [guid]::NewGuid().ToString("N"))
    $childScript = Join-Path $selfTestRoot "child.ps1"
    $marker = Join-Path $selfTestRoot "received.txt"
    try {
        New-Item -ItemType Directory -Path $selfTestRoot | Out-Null
        @'
[CmdletBinding()]
param([string]$RepositoryRoot, [string]$OutputDirectory, [string]$MarkerPath)
if ([string]::IsNullOrWhiteSpace($RepositoryRoot) -or [string]::IsNullOrWhiteSpace($OutputDirectory)) { exit 2 }
("{0}|{1}" -f $RepositoryRoot, $OutputDirectory) | Set-Content -LiteralPath $MarkerPath -Encoding UTF8
exit 0
'@ | Set-Content -LiteralPath $childScript -Encoding UTF8
        $expectedRepository = "named-repository"
        $expectedOutput = "named-output"
        Invoke-GateStep "named-parameter-self-test" $childScript @{
            RepositoryRoot = $expectedRepository
            OutputDirectory = $expectedOutput
            MarkerPath = $marker
        }
        $received = Get-Content -LiteralPath $marker -Raw -Encoding UTF8
        if ($received.Trim() -ne "$expectedRepository|$expectedOutput") { throw "Named child parameters were not propagated exactly." }
        Write-Output "Named-parameter self-test PASS."
        exit 0
    }
    catch {
        Write-Error $_.Exception.Message
        exit 2
    }
    finally {
        Remove-Item -LiteralPath $selfTestRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Read-NativeSummary {
    param([string]$EvidenceDirectory)
    $files = @(Get-ChildItem -LiteralPath $EvidenceDirectory -Filter "d3a-native-validation.json" -File -Recurse)
    if ($files.Count -ne 1) { throw "Expected one d3a-native-validation.json under $EvidenceDirectory; found $($files.Count)." }
    return ConvertFrom-JsonPreservingDates (Get-Content -LiteralPath $files[0].FullName -Raw -Encoding UTF8)
}

function Assert-S22Result {
    param([object]$Summary)
    $matches = @($Summary.Results | Where-Object { $_.RunType -eq "matrix" -and $_.Scenario -eq "S22-invalid-folder-configuration" })
    if ($matches.Count -ne 1) { throw "S22 evidence does not contain exactly one matrix result." }
    $result = $matches[0]
    if ($result.NativeStatus -ne "PASS" -or $result.ActualStatus -ne "INVALID") { throw "S22 did not produce a fresh PASS/INVALID result." }
    if ($result.ErrorCodes -notmatch "(^|;)INVALID_FOLDER_CONFIGURATION(;|$)") { throw "S22 did not emit INVALID_FOLDER_CONFIGURATION." }
    if ([int]$result.FactRows -ne 0 -or [int]$result.AggregateRows -ne 0) { throw "S22 INVALID result published FACT or AGGREGATE rows." }
    if ([string]::IsNullOrWhiteSpace([string]$result.SnapshotId) -or [string]::IsNullOrWhiteSpace([string]$result.EvaluationTimestampUtc)) { throw "S22 did not publish a fresh snapshot identity." }
    if (-not [string]::IsNullOrWhiteSpace([string]$result.PreviousSnapshotId) -and $result.SnapshotId -eq $result.PreviousSnapshotId) { throw "S22 returned the previous snapshot identity." }
    return $result
}

function Assert-ConfigurationResults {
    param([object]$Summary)
    $results = @($Summary.Results | Where-Object { $_.RunType -eq "configuration" })
    if ($results.Count -ne 6) { throw "Expected six configuration results; found $($results.Count)." }
    foreach ($result in $results) {
        if ($result.NativeStatus -ne "PASS" -or $result.ActualStatus -ne "INVALID") { throw "Configuration case $($result.CaseName) did not pass as INVALID." }
        if ([int]$result.FactRows -ne 0 -or [int]$result.AggregateRows -ne 0) { throw "Configuration case $($result.CaseName) published FACT or AGGREGATE rows." }
    }
    return $results
}

function Assert-S27Result {
    param([string]$EvidenceDirectory)
    $path = Join-Path $EvidenceDirectory "s27-native-discovery.json"
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw "S27 evidence file is missing." }
    $result = Get-Content -LiteralPath $path -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($result.NativeStatus -ne "PASS") { throw "S27 did not pass its dedicated native discovery gate." }
    return $result
}

try {
    if (-not (Test-Path -LiteralPath $repo -PathType Container)) { throw "RepositoryRoot does not exist." }
    if (-not (Test-Path -LiteralPath $WorkbookTemplate -PathType Leaf)) { throw "WorkbookTemplate does not exist." }
    if (Test-Path -LiteralPath $output) { throw "OutputDirectory already exists; choose a new evidence directory." }
    $repoPrefix = ($repo.TrimEnd('\', '/') + [System.IO.Path]::DirectorySeparatorChar)
    if (($output + [System.IO.Path]::DirectorySeparatorChar).StartsWith($repoPrefix, [System.StringComparison]::OrdinalIgnoreCase)) { throw "OutputDirectory must be outside the repository checkout." }
    $parent = Split-Path -Parent $output
    if (-not (Test-Path -LiteralPath $parent -PathType Container)) { New-Item -ItemType Directory -Path $parent | Out-Null }
    New-Item -ItemType Directory -Path $output | Out-Null
    $outputCreated = $true

    $preflight = Join-Path $output "preflight"
    Invoke-GateStep "windows-preflight" (Join-Path $PSScriptRoot "preflight_d3a_windows.ps1") @{
        RepositoryRoot = $repo
        OutputDirectory = $preflight
    }

    $s22Directory = Join-Path $output "s22"
    Invoke-GateStep "s22-invalid-folder" (Join-Path $PSScriptRoot "run_d3a_native_validation.ps1") @{
        WorkbookTemplate = $WorkbookTemplate
        RepositoryRoot = $repo
        OutputDirectory = $s22Directory
        ScenarioName = "S22-invalid-folder-configuration"
    }
    $s22Summary = Read-NativeSummary $s22Directory
    $s22Result = Assert-S22Result $s22Summary

    $configurationDirectory = Join-Path $output "configuration"
    Invoke-GateStep "configuration-mutations" (Join-Path $PSScriptRoot "run_d3a_native_validation.ps1") @{
        WorkbookTemplate = $WorkbookTemplate
        RepositoryRoot = $repo
        OutputDirectory = $configurationDirectory
        ConfigurationOnly = $true
    }
    $configurationSummary = Read-NativeSummary $configurationDirectory
    $configurationResults = Assert-ConfigurationResults $configurationSummary

    $s27Directory = Join-Path $output "s27"
    Invoke-GateStep "s27-native-discovery" (Join-Path $PSScriptRoot "run_d3a_s27_native.ps1") @{
        RepositoryRoot = $repo
        OutputDirectory = $s27Directory
    }
    $s27Result = Assert-S27Result $s27Directory

    $report = [ordered]@{
        Tool = "run_d3a_d3_operator_gate.ps1"
        RepositorySha = (git -C $repo rev-parse HEAD 2>$null)
        Status = "PASS"
        RepeatsWarningScenarios = $false
        RepeatsFullMatrix = $false
        Steps = @($steps)
        S22 = $s22Result
        ConfigurationCases = @($configurationResults | ForEach-Object { $_.CaseName })
        S27 = $s27Result
    }
}
catch {
    $exitCode = if ($_.Exception.Message -match "exited with code 3") { 3 } else { 2 }
    $report = [ordered]@{
        Tool = "run_d3a_d3_operator_gate.ps1"
        RepositorySha = if (Test-Path -LiteralPath $repo -PathType Container) { git -C $repo rev-parse HEAD 2>$null } else { "" }
        Status = if ($exitCode -eq 3) { "NOT RUN" } else { "FAIL" }
        RepeatsWarningScenarios = $false
        RepeatsFullMatrix = $false
        Steps = @($steps)
        Error = $_.Exception.Message
    }
}

if ($null -ne $report -and $outputCreated) {
    $report | ConvertTo-Json -Depth 20 | Set-Content -LiteralPath (Join-Path $output "d3a-d3-operator-gate.json") -Encoding UTF8
    $report | ConvertTo-Json -Depth 20
}
exit $exitCode

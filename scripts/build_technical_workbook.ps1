[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$OutputPath,

    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$SourceFolder,

    [string]$QueryDirectory = (Join-Path $PSScriptRoot "..\power-query"),
    [string]$LogPath
)

# Windows/Excel-only preparation utility. It creates a technical workbook in
# an operator-owned evidence directory. Native Power Query execution remains
# unverified until the separate operator harness is run on Windows.
$ErrorActionPreference = "Stop"
$exitCode = 0
$excel = $null
$workbook = $null
$validatedLogPath = $null
Import-Module (Join-Path $PSScriptRoot "FormulaRoundTrip.psm1") -Force

function Normalize-DirectoryPath {
    param([Parameter(Mandatory = $true)][string]$Path)
    $full = [System.IO.Path]::GetFullPath($Path)
    return $full.TrimEnd([System.IO.Path]::DirectorySeparatorChar, [System.IO.Path]::AltDirectorySeparatorChar)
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

function Write-Log {
    param([Parameter(Mandatory = $true)][string]$Message)
    if ([string]::IsNullOrWhiteSpace($validatedLogPath)) {
        throw "The log path was not validated; refusing to write an unverified log."
    }
    $line = "{0} {1}" -f ([DateTime]::UtcNow.ToString("o")), $Message
    Add-Content -LiteralPath $validatedLogPath -Value $line -Encoding UTF8
    Write-Verbose $line
}

function Release-ComObject {
    param([object]$Value)
    if ($null -ne $Value -and [System.Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value)
    }
}

function Get-OrCreateSheet {
    param([object]$Book, [string]$Name)
    try { return $Book.Worksheets.Item($Name) }
    catch {
        $sheet = $Book.Worksheets.Add()
        $sheet.Name = $Name
        return $sheet
    }
}

function Assert-ConfigurationTable {
    param([object]$Sheet, [string]$TableName, [string[][]]$Expected)
    $table = $Sheet.ListObjects.Item($TableName)
    if ($table.Range.Rows.Count -ne $Expected.Count -or $table.Range.Columns.Count -ne $Expected[0].Count) {
        throw "Configuration table $TableName has an unexpected shape."
    }
    for ($row = 0; $row -lt $Expected.Count; $row++) {
        for ($column = 0; $column -lt $Expected[$row].Count; $column++) {
            $actualValue = $table.Range.Item($row + 1, $column + 1).Value2
            if ($actualValue -isnot [string]) {
                throw "Configuration table $TableName contains a non-text Value2 at row $row column $column."
            }
            if ([string]$actualValue -ne $Expected[$row][$column]) {
                throw "Configuration table $TableName differs at row $row column $column."
            }
        }
    }
}

function New-RectangularValues {
    param([Parameter(Mandatory = $true)][string[][]]$Rows)
    $array = New-Object 'object[,]' $Rows.Count, $Rows[0].Count
    for ($row = 0; $row -lt $Rows.Count; $row++) {
        for ($column = 0; $column -lt $Rows[$row].Count; $column++) {
            $array[$row, $column] = $Rows[$row][$column]
        }
    }
    # Unary comma prevents PowerShell from enumerating object[,] through the
    # pipeline and guarantees one rectangular COM value is returned.
    return ,$array
}

function Assert-RectangularValues {
    param([object]$Value, [int]$Rows, [int]$Columns)
    if ($null -eq $Value -or $Value.GetType().FullName -ne "System.Object[,]" -or $Value.Rank -ne 2) {
        throw "Configuration values must be one System.Object[,] value."
    }
    if ($Value.GetLength(0) -ne $Rows -or $Value.GetLength(1) -ne $Columns) {
        throw "Configuration values have unexpected dimensions."
    }
}

function Assert-NewFilePath {
    param([string]$Path, [string]$Label)
    if (Test-Path -LiteralPath $Path) {
        $item = Get-Item -LiteralPath $Path -Force
        if (($item.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
            throw "$Label is a reparse point; refusing to write."
        }
        throw "$Label already exists; overwriting is never allowed."
    }
}

function Assert-QueryFormulas {
    param([object]$Book, [object]$Manifest, [string]$Directory)
    $exactMatches = 0
    $normalizedMatches = 0
    foreach ($entry in $Manifest.query_order) {
        $queryPath = Join-Path $Directory $entry.file
        $expectedFormula = Get-Content -LiteralPath $queryPath -Raw -Encoding UTF8
        $actualFormula = [string]$Book.Queries.Item($entry.name).Formula
        $comparison = Compare-MFormulaText $expectedFormula $actualFormula
        if (-not $comparison.Match) {
            Write-Log "Formula FORMULA_MISMATCH for $($entry.name) after save/reopen; ExpectedLength=$($comparison.ExpectedLength); ActualLength=$($comparison.ActualLength)."
            throw "FORMULA_MISMATCH for $($entry.name) after save/reopen."
        }
        if ($comparison.Status -eq "EXACT_MATCH") { $exactMatches++ } else { $normalizedMatches++ }
    }
    Write-Log "Formula verification PASS after save/reopen; queries=$(@($Manifest.query_order).Count); exact=$exactMatches; normalized=$normalizedMatches."
}

try {
    # Resolve and validate every path before creating a log, workbook or folder.
    $resolvedOutput = [System.IO.Path]::GetFullPath($OutputPath)
    $resolvedSource = Normalize-DirectoryPath $SourceFolder
    $resolvedQueries = Normalize-DirectoryPath $QueryDirectory
    $repositoryRoot = Normalize-DirectoryPath (Join-Path $PSScriptRoot "..")
    if ([string]::IsNullOrWhiteSpace($LogPath)) {
        $LogPath = Join-Path (Split-Path -Parent $resolvedOutput) "ETLens_D3a_build.log"
    }
    $resolvedLog = [System.IO.Path]::GetFullPath($LogPath)

    if (-not (Test-Path -LiteralPath $resolvedSource -PathType Container)) { throw "SourceFolder does not exist or is not a directory." }
    if (-not (Test-Path -LiteralPath $resolvedQueries -PathType Container)) { throw "QueryDirectory does not exist." }
    Assert-NoReparsePoint $resolvedSource
    Assert-NoReparsePoint $resolvedQueries
    Assert-NoReparsePoint (Split-Path -Parent $resolvedOutput)
    Assert-NoReparsePoint (Split-Path -Parent $resolvedLog)

    if ((Test-PathWithin $resolvedOutput $resolvedSource) -or (Test-PathWithin $resolvedLog $resolvedSource)) { throw "Output and log must be outside SourceFolder." }
    if ((Test-PathWithin $resolvedOutput $resolvedQueries) -or (Test-PathWithin $resolvedLog $resolvedQueries)) { throw "Output and log must be outside QueryDirectory." }
    if ((Test-PathWithin $resolvedOutput $repositoryRoot) -or (Test-PathWithin $resolvedLog $repositoryRoot)) { throw "Output and log must be outside the repository checkout." }
    if ([System.StringComparer]::OrdinalIgnoreCase.Equals($resolvedOutput, $resolvedLog)) { throw "OutputPath and LogPath must be different files." }
    if ([System.IO.Path]::GetExtension($resolvedOutput) -ine ".xlsx") { throw "OutputPath must use the .xlsx extension." }
    Assert-NewFilePath $resolvedOutput "OutputPath"
    Assert-NewFilePath $resolvedLog "LogPath"
    foreach ($sourceEntry in Get-ChildItem -LiteralPath $resolvedSource -Force) { Assert-NoReparsePoint $sourceEntry.FullName }
    foreach ($queryEntry in Get-ChildItem -LiteralPath $resolvedQueries -Force) { Assert-NoReparsePoint $queryEntry.FullName }

    $manifestPath = Join-Path $resolvedQueries "manifest.json"
    if (-not (Test-Path -LiteralPath $manifestPath -PathType Leaf)) { throw "manifest.json is missing from QueryDirectory." }
    Assert-NoReparsePoint $manifestPath
    $manifest = Get-Content -LiteralPath $manifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
    $addExactMatches = 0
    $addNormalizedMatches = 0
    $sourceHashes = [System.Collections.Generic.List[string]]::new()
    foreach ($entry in $manifest.query_order) {
        $queryPath = Join-Path $resolvedQueries $entry.file
        if (-not (Test-Path -LiteralPath $queryPath -PathType Leaf)) { throw "Missing M source for query $($entry.name)." }
        Assert-NoReparsePoint $queryPath
    }

    $outputParent = Split-Path -Parent $resolvedOutput
    $logParent = Split-Path -Parent $resolvedLog
    if (-not (Test-Path -LiteralPath $outputParent -PathType Container)) { New-Item -ItemType Directory -Path $outputParent -Force | Out-Null }
    if (-not (Test-Path -LiteralPath $logParent -PathType Container)) { New-Item -ItemType Directory -Path $logParent -Force | Out-Null }
    $validatedLogPath = $resolvedLog

    Write-Log "Starting technical workbook preparation."
    Write-Log "Source and output paths passed preflight; local paths remain private evidence."

    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $workbook = $excel.Workbooks.Add()

    $settingsExpected = [string[][]]@(
        @("Setting", "Value"),
        @("SourceFolder", $resolvedSource),
        @("TargetAttainment", "1"),
        @("TargetScrap", "0.03"),
        @("TimestampZone", "UTC")
    )
    $settings = Get-OrCreateSheet -Book $workbook -Name "Settings"
    $settings.Range("A1:B5").NumberFormat = "@"
    $settingsValues = New-RectangularValues $settingsExpected
    Assert-RectangularValues $settingsValues 5 2
    $settings.Range("A1:B5").Value2 = $settingsValues
    $settingsTable = $settings.ListObjects.Add(1, $settings.Range("A1:B5"), $null, 1)
    $settingsTable.Name = "cfg_Settings"

    $plantsExpected = [string[][]]@(
        @("Plant", "FileName"),
        @("A", "plant-a.xlsx"),
        @("B", "plant-b.xlsx"),
        @("C", "plant-c.xlsx")
    )
    $plants = Get-OrCreateSheet -Book $workbook -Name "PlantConfig"
    $plants.Range("A1:B4").NumberFormat = "@"
    $plantsValues = New-RectangularValues $plantsExpected
    Assert-RectangularValues $plantsValues 4 2
    $plants.Range("A1:B4").Value2 = $plantsValues
    $plantsTable = $plants.ListObjects.Add(1, $plants.Range("A1:B4"), $null, 1)
    $plantsTable.Name = "cfg_Plants"
    Assert-ConfigurationTable $settings "cfg_Settings" $settingsExpected
    Assert-ConfigurationTable $plants "cfg_Plants" $plantsExpected

    foreach ($entry in $manifest.query_order) {
        $queryPath = Join-Path $resolvedQueries $entry.file
        if (-not (Test-Path -LiteralPath $queryPath -PathType Leaf)) { throw "Missing M source for query $($entry.name)." }
        $formula = Get-Content -LiteralPath $queryPath -Raw -Encoding UTF8
        [void]$workbook.Queries.Add($entry.name, $formula)
        $embeddedFormula = [string]$workbook.Queries.Item($entry.name).Formula
        $comparison = Compare-MFormulaText $formula $embeddedFormula
        if (-not $comparison.Match) {
            Write-Log "Formula FORMULA_MISMATCH for $($entry.name) after Queries.Add; ExpectedLength=$($comparison.ExpectedLength); ActualLength=$($comparison.ActualLength)."
            throw "FORMULA_MISMATCH for $($entry.name) after Queries.Add."
        }
        if ($comparison.Status -eq "EXACT_MATCH") { $addExactMatches++ } else { $addNormalizedMatches++ }
        $sourceHash = (Get-FileHash -LiteralPath $queryPath -Algorithm SHA256).Hash
        $sourceHashes.Add("$($entry.name)=$sourceHash")
    }
    Write-Log "Formula verification PASS after Queries.Add; queries=$(@($manifest.query_order).Count); exact=$addExactMatches; normalized=$addNormalizedMatches."
    Write-Log ("M source SHA256: " + ($sourceHashes -join "; "))

    $workbook.SaveAs($resolvedOutput, 51)
    $workbook.Close($false)
    Release-ComObject $workbook
    $workbook = $null
    # Reopen the saved file before any candidate load. This verifies the actual
    # persisted configuration/query formulas rather than only the COM objects.
    $workbook = $excel.Workbooks.Open($resolvedOutput)
    Assert-ConfigurationTable $workbook.Worksheets.Item("Settings") "cfg_Settings" $settingsExpected
    Assert-ConfigurationTable $workbook.Worksheets.Item("PlantConfig") "cfg_Plants" $plantsExpected
    Assert-QueryFormulas $workbook $manifest $resolvedQueries

    foreach ($connection in $workbook.Connections) {
        try { $connection.OLEDBConnection.BackgroundQuery = $false } catch { Write-Log "BackgroundQuery could not be set for one connection; operator must verify it manually." }
    }
    $snapshot = Get-OrCreateSheet -Book $workbook -Name "Snapshot"
    $loadSucceeded = $false
    try {
        # Candidate Mashup connection: workbook data source, exact Location,
        # explicit SELECT and foreground refresh. Completion is not acceptance.
        $connectionString = 'OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=fact_Operations;Extended Properties=""'
        # Keep the physical load out of the workbook data model.  The operator
        # harness validates one worksheet table/connection only.
        $mashupConnection = $workbook.Connections.Add2("ETLens fact_Operations", "Connection to fact_Operations", $connectionString, "fact_Operations", 1, $false)
        $mashupConnection.OLEDBConnection.CommandText = 'SELECT * FROM [fact_Operations]'
        $mashupConnection.OLEDBConnection.BackgroundQuery = $false
        $loaded = $snapshot.ListObjects.Add(0, $mashupConnection, $true, 1, $snapshot.Range("A1"))
        $loaded.Name = "tbl_fact_Operations"
        $loadSucceeded = $true
        Write-Log "Candidate fact_Operations load call completed without COM error; native verification remains NOT RUN."
    }
    catch {
        Write-Log "UNVERIFIED LOAD: $($_.Exception.Message)"
        Write-Log "Manual fallback: use the existing queries in Power Query, load only fact_Operations, and keep all other queries connection-only."
    }
    $workbook.Save()
    if (-not $loadSucceeded) {
        $exitCode = 3
        Write-Warning "Workbook and queries were prepared, but the candidate load API was not verified. Follow the operator guide."
    }
    else {
        Write-Log "Preparation completed; Refresh All, scenario validation and recovery remain NOT RUN."
    }
}
catch {
    $exitCode = 1
    if (-not [string]::IsNullOrWhiteSpace($validatedLogPath)) {
        try { Write-Log "ERROR: $($_.Exception.Message)" } catch { }
    }
    Write-Error $_
}
finally {
    if ($null -ne $workbook) {
        try { $workbook.Close($false) } catch { }
        Release-ComObject $workbook
    }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch { }
        Release-ComObject $excel
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

exit $exitCode

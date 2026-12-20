[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$OutputPath,

    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$SourceFolder,

    [string]$QueryDirectory = (Join-Path $PSScriptRoot "..\power-query"),
    [string]$LogPath,
    [switch]$Force
)

# D3a operator utility. This script is intentionally Windows/Excel-only and is
# not executed in the Linux development environment. The load API is marked
# unverified until a real Microsoft 365 Excel Desktop run confirms it.
$ErrorActionPreference = "Stop"
$exitCode = 0
$excel = $null
$workbook = $null

function Write-Log {
    param([string]$Message)
    $line = "{0} {1}" -f ([DateTime]::UtcNow.ToString("o")), $Message
    Add-Content -LiteralPath $LogPath -Value $line -Encoding UTF8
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
    try {
        return $Book.Worksheets.Item($Name)
    }
    catch {
        $sheet = $Book.Worksheets.Add()
        $sheet.Name = $Name
        return $sheet
    }
}

try {
    $resolvedOutput = [System.IO.Path]::GetFullPath($OutputPath)
    $resolvedSource = [System.IO.Path]::GetFullPath($SourceFolder)
    $resolvedQueries = [System.IO.Path]::GetFullPath($QueryDirectory)
    if ([string]::IsNullOrWhiteSpace($LogPath)) {
        $LogPath = "$resolvedOutput.build.log"
    }
    if ((Test-Path -LiteralPath $resolvedOutput) -and -not $Force) {
        throw "Refusing to overwrite an existing output workbook. Pass -Force explicitly."
    }
    if (-not (Test-Path -LiteralPath $resolvedSource -PathType Container)) {
        throw "SourceFolder does not exist or is not a directory."
    }
    if (-not (Test-Path -LiteralPath $resolvedQueries -PathType Container)) {
        throw "QueryDirectory does not exist."
    }

    $manifestPath = Join-Path $resolvedQueries "manifest.json"
    $manifest = Get-Content -LiteralPath $manifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
    $LogPath = [System.IO.Path]::GetFullPath($LogPath)
    $logParent = Split-Path -Parent $LogPath
    if (-not (Test-Path -LiteralPath $logParent)) {
        New-Item -ItemType Directory -Path $logParent -Force | Out-Null
    }
    Write-Log "Starting technical workbook preparation."
    Write-Log "Repository M source directory: $resolvedQueries"

    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $workbook = $excel.Workbooks.Add()

    $settings = Get-OrCreateSheet -Book $workbook -Name "Settings"
    $settings.Range("A1:B5").Value2 = @(
        @("Setting", "Value"),
        @("SourceFolder", $resolvedSource),
        @("TargetAttainment", "1"),
        @("TargetScrap", "0.03"),
        @("TimestampZone", "UTC")
    )
    $settingsTable = $settings.ListObjects.Add(1, $settings.Range("A1:B5"), $null, 1)
    $settingsTable.Name = "cfg_Settings"

    $plants = Get-OrCreateSheet -Book $workbook -Name "PlantConfig"
    $plants.Range("A1:B4").Value2 = @(
        @("Plant", "FileName"),
        @("A", "plant-a.xlsx"),
        @("B", "plant-b.xlsx"),
        @("C", "plant-c.xlsx")
    )
    $plantsTable = $plants.ListObjects.Add(1, $plants.Range("A1:B4"), $null, 1)
    $plantsTable.Name = "cfg_Plants"

    foreach ($entry in $manifest.query_order) {
        $queryPath = Join-Path $resolvedQueries $entry.file
        if (-not (Test-Path -LiteralPath $queryPath -PathType Leaf)) {
            throw "Missing M source for query $($entry.name): $queryPath"
        }
        $formula = Get-Content -LiteralPath $queryPath -Raw -Encoding UTF8
        [void]$workbook.Queries.Add($entry.name, $formula)
        $embeddedFormula = [string]$workbook.Queries.Item($entry.name).Formula
        if ($embeddedFormula -ne $formula) {
            throw "Workbook.Queries.Formula mismatch for $($entry.name)."
        }
        $sourceHash = (Get-FileHash -LiteralPath $queryPath -Algorithm SHA256).Hash
        Write-Log "Added and formula-verified query $($entry.name) from $($entry.file); SHA256=$sourceHash."
    }

    # Save once before attempting the provider connection. The Mashup OLE DB
    # load string is an Excel Desktop API candidate, not a D3a native result.
    $workbook.SaveAs($resolvedOutput, 51)
    $snapshot = Get-OrCreateSheet -Book $workbook -Name "Snapshot"
    $loadSucceeded = $false
    try {
        $connection = 'OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=' + $resolvedOutput + ';Location=fact_Operations;Extended Properties=""'
        $loaded = $snapshot.ListObjects.Add(0, $connection, $true, $null, $snapshot.Range("A1"))
        $loaded.Name = "tbl_fact_Operations"
        $loadSucceeded = $true
        Write-Log "fact_Operations load API completed without COM error. Native verification is still required."
    }
    catch {
        Write-Log "UNVERIFIED LOAD: $($_.Exception.Message)"
        Write-Log "Manual fallback: Excel Data > Get Data > From Other Sources > Blank Query; add each M formula from power-query in manifest order; load only fact_Operations to Snapshot; keep remaining queries connection-only."
    }
    $workbook.Save()
    if (-not $loadSucceeded) {
        $exitCode = 3
        Write-Warning "Workbook and queries were prepared, but the COM load API was not verified. Follow the manual fallback in docs/architecture/D3a-operator-guide.md."
    }
    else {
        Write-Log "Workbook preparation completed; native Refresh All and output verification remain NOT RUN."
    }
}
catch {
    $exitCode = 1
    if ([string]::IsNullOrWhiteSpace($LogPath)) {
        $LogPath = Join-Path (Get-Location) "d3a-build.log"
    }
    try { Write-Log "ERROR: $($_.Exception.Message)" } catch { }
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

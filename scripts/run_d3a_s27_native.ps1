[CmdletBinding()]
param(
    [string]$RepositoryRoot = (Join-Path $PSScriptRoot ".."),
    [Parameter(Mandatory = $true)][string]$OutputDirectory
)

# Isolated native M test for S27. This creates a disposable workbook with only
# cfg_Plants, fn_DiscoverExpectedFiles and the S27 test query; it never adds a
# product fact load and never modifies the repository.
$ErrorActionPreference = "Stop"
$repo = [System.IO.Path]::GetFullPath($RepositoryRoot)
$output = [System.IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $output) { throw "OutputDirectory already exists; choose a new evidence directory." }
$repoPrefix = ($repo.TrimEnd('\', '/') + [System.IO.Path]::DirectorySeparatorChar)
if (($output + [System.IO.Path]::DirectorySeparatorChar).StartsWith($repoPrefix, [System.StringComparison]::OrdinalIgnoreCase)) { throw "OutputDirectory must be outside the repository checkout." }
$parent = Split-Path -Parent $output
if (-not (Test-Path -LiteralPath $parent -PathType Container)) { New-Item -ItemType Directory -Path $parent | Out-Null }
New-Item -ItemType Directory -Path $output | Out-Null
$evidence = [ordered]@{ Case = "S27-native-discovery"; NativeStatus = "NOT RUN"; Expected = "AMBIGUOUS_EXPECTED_FILE without MISSING_EXPECTED_FILE"; Reason = "Microsoft 365 Excel Desktop COM is unavailable." }
$excel = $null; $book = $null
try {
    try { $excel = New-Object -ComObject Excel.Application; $excel.Visible = $false; $excel.DisplayAlerts = $false } catch { $excel = $null }
    if ($null -ne $excel) {
        $book = $excel.Workbooks.Add()
        $sheet = $book.Worksheets.Item(1); $sheet.Name = "PlantConfig"; $sheet.Range("A1:B4").NumberFormat = "@"
        $values = New-Object 'object[,]' 4, 2
        $values[0,0] = "Plant"; $values[0,1] = "FileName"; $values[1,0] = "A"; $values[1,1] = "plant-a.xlsx"; $values[2,0] = "B"; $values[2,1] = "plant-b.xlsx"; $values[3,0] = "C"; $values[3,1] = "plant-c.xlsx"
        $sheet.Range("A1:B4").Value2 = $values
        $table = $sheet.ListObjects.Add(1, $sheet.Range("A1:B4"), $null, 1); $table.Name = "cfg_Plants"
        foreach ($name in @("cfg_Plants", "fn_DiscoverExpectedFiles", "S27_Discovery_Test")) {
            $file = if ($name -eq "S27_Discovery_Test") { Join-Path $repo "tests\d3a_s27_discovery_test.m" } else { Join-Path $repo ("power-query\{0}.m" -f $name) }
            [void]$book.Queries.Add($name, (Get-Content -LiteralPath $file -Raw -Encoding UTF8))
        }
        $sheetOut = $book.Worksheets.Add(); $sheetOut.Name = "S27Result"
        $connectionString = 'OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=S27_Discovery_Test;Extended Properties=""'
        $connection = $book.Connections.Add2("ETLens S27 discovery", "S27 synthetic discovery", $connectionString, "S27_Discovery_Test", 1, $false)
        $connection.OLEDBConnection.CommandText = 'SELECT * FROM [S27_Discovery_Test]'; $connection.OLEDBConnection.BackgroundQuery = $false
        $loaded = $sheetOut.ListObjects.Add(0, $connection, $true, 1, $sheetOut.Range("A1")); $loaded.Name = "tbl_S27_Discovery_Test"
        $book.RefreshAll(); Start-Sleep -Seconds 2
        $text = ($sheetOut.UsedRange.Value2 | Out-String)
        if ($text -match "AMBIGUOUS_EXPECTED_FILE" -and $text -notmatch "MISSING_EXPECTED_FILE") { $evidence.NativeStatus = "PASS"; $evidence.Reason = "Production discovery function returned the expected collision result." } else { $evidence.NativeStatus = "FAIL"; $evidence.Reason = "S27 result did not prove the expected collision precedence." }
    }
}
finally {
    if ($null -ne $book) { try { $book.Close($false) } catch { } }
    if ($null -ne $excel) { try { $excel.Quit() } catch { } }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
$json = Join-Path $output "s27-native-discovery.json"; $evidence | ConvertTo-Json | Set-Content -LiteralPath $json -Encoding UTF8
if ($evidence.NativeStatus -eq "FAIL") { exit 2 }
if ($evidence.NativeStatus -eq "NOT RUN") { exit 3 }
exit 0

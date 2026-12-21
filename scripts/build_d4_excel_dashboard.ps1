[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$WorkbookTemplate,

    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$OutputPath,

    [string]$LogPath
)

# Windows/Excel-only D4 presentation builder. The D3 workbook is copied before
# Excel opens it, so the accepted technical workbook is never modified. The
# script only adds native Excel presentation formulas, tables and charts; it
# does not edit Power Query formulas or create a second data integration path.
$ErrorActionPreference = "Stop"
$excel = $null
$workbook = $null
$validatedLogPath = $null
$exitCode = 0

function Normalize-PathValue {
    param([Parameter(Mandatory = $true)][string]$Path)
    return [System.IO.Path]::GetFullPath($Path).TrimEnd([System.IO.Path]::DirectorySeparatorChar, [System.IO.Path]::AltDirectorySeparatorChar)
}

function Test-PathWithin {
    param([Parameter(Mandatory = $true)][string]$Candidate, [Parameter(Mandatory = $true)][string]$Parent)
    $candidateValue = (Normalize-PathValue $Candidate) + [System.IO.Path]::DirectorySeparatorChar
    $parentValue = (Normalize-PathValue $Parent) + [System.IO.Path]::DirectorySeparatorChar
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
    if ([string]::IsNullOrWhiteSpace($validatedLogPath)) { throw "The log path was not validated." }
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

function Get-OrCreateWorksheet {
    param([Parameter(Mandatory = $true)][object]$Book, [Parameter(Mandatory = $true)][string]$Name)
    try { return $Book.Worksheets.Item($Name) }
    catch {
        $sheet = $Book.Worksheets.Add()
        $sheet.Name = $Name
        return $sheet
    }
}

function Get-ListObjectByName {
    param([Parameter(Mandatory = $true)][object]$Book, [Parameter(Mandatory = $true)][string]$Name)
    foreach ($sheet in @($Book.Worksheets)) {
        foreach ($table in @($sheet.ListObjects)) {
            if ([string]::Equals([string]$table.Name, $Name, [System.StringComparison]::OrdinalIgnoreCase)) {
                return $table
            }
        }
    }
    return $null
}

function Set-Formula {
    param([Parameter(Mandatory = $true)][object]$Range, [Parameter(Mandatory = $true)][string]$Formula)
    $target = $Range
    try { $target = $Range.Cells.Item(1, 1) } catch { }
    $worksheetName = "<unknown>"
    $address = "<unknown>"
    try { $worksheetName = [string]$target.Worksheet.Name } catch { }
    try { $address = [string]$target.Address($false, $false) } catch { }
    try {
        # Formula2 is required for dynamic-array semantics. A Formula fallback
        # can silently change spill behavior, so the original COM exception is
        # preserved and surfaced with the exact assignment context.
        $target.Formula2 = $Formula
    }
    catch {
        $originalException = $_.Exception
        $message = "FORMULA2_ASSIGNMENT_ERROR worksheet=$worksheetName address=$address method=Formula2 formula=$Formula original=$($originalException.Message)"
        try { Write-Log $message } catch { }
        throw [System.InvalidOperationException]::new($message, $originalException)
    }
}

function Set-MergedText {
    param(
        [Parameter(Mandatory = $true)][object]$Sheet,
        [Parameter(Mandatory = $true)][string]$Address,
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Text,
        [int]$FontSize = 12,
        [int]$FontColor = 0,
        [int]$FillColor = 0,
        [bool]$Bold = $false
    )
    $range = $Sheet.Range($Address)
    try { $range.UnMerge() } catch { }
    $range.Merge()
    $range.Cells.Item(1, 1).Value2 = $Text
    $range.Font.Name = "Aptos"
    $range.Font.Size = $FontSize
    $range.Font.Bold = $Bold
    $range.Font.Color = $FontColor
    if ($FillColor -ne 0) { $range.Interior.Color = $FillColor }
    $range.HorizontalAlignment = -4108
    $range.VerticalAlignment = -4108
    return $range
}

function Set-WorkbookName {
    param([Parameter(Mandatory = $true)][object]$Book, [Parameter(Mandatory = $true)][string]$Name, [Parameter(Mandatory = $true)][string]$RefersTo)
    try { $Book.Names.Item($Name).Delete() } catch { }
    try {
        [void]$Book.Names.Add($Name, $RefersTo)
    }
    catch {
        $originalException = $_.Exception
        $message = "WORKBOOK_NAME_ASSIGNMENT_ERROR name=$Name refersTo=$RefersTo method=Workbook.Names.Add original=$($originalException.Message)"
        try { Write-Log $message } catch { }
        throw [System.InvalidOperationException]::new($message, $originalException)
    }
}

function Set-ListValidation {
    param([Parameter(Mandatory = $true)][object]$Range, [Parameter(Mandatory = $true)][string]$SourceExpression)
    $worksheetName = "<unknown>"
    $address = "<unknown>"
    try { $worksheetName = [string]$Range.Worksheet.Name } catch { }
    try { $address = [string]$Range.Address($false, $false) } catch { }
    try {
        $Range.Validation.Delete()
        $Range.Validation.Add(3, 1, 1, $SourceExpression)
        $Range.Validation.IgnoreBlank = $true
        $Range.Validation.InCellDropdown = $true
    }
    catch {
        $originalException = $_.Exception
        $message = "DATA_VALIDATION_ASSIGNMENT_ERROR worksheet=$worksheetName address=$address source=$SourceExpression method=Validation.Add original=$($originalException.Message)"
        try { Write-Log $message } catch { }
        throw [System.InvalidOperationException]::new($message, $originalException)
    }
}

function Clear-PresentationSheet {
    param([Parameter(Mandatory = $true)][object]$Sheet)
    foreach ($chartObject in @($Sheet.ChartObjects())) { $chartObject.Delete() }
    foreach ($shape in @($Sheet.Shapes)) { try { $shape.Delete() } catch { } }
    try { $Sheet.Cells.Clear() } catch { $Sheet.UsedRange.Clear() }
}

function Set-ChartSeries {
    param(
        [Parameter(Mandatory = $true)][object]$Series,
        [Parameter(Mandatory = $true)][string]$BookName,
        [Parameter(Mandatory = $true)][string]$XName,
        [Parameter(Mandatory = $true)][string]$YName,
        [Parameter(Mandatory = $true)][string]$FallbackX,
        [Parameter(Mandatory = $true)][string]$FallbackY
    )
    try {
        $Series.XValues = "=$BookName!$XName"
        $Series.Values = "=$BookName!$YName"
    }
    catch {
        $Series.XValues = $FallbackX
        $Series.Values = $FallbackY
        Write-Log "Chart named-range binding fell back to bounded presentation ranges for $YName."
    }
}

function Rgb {
    param([int]$Red, [int]$Green, [int]$Blue)
    return $Red + (256 * $Green) + (65536 * $Blue)
}

try {
    $resolvedTemplate = Normalize-PathValue $WorkbookTemplate
    $resolvedOutput = Normalize-PathValue $OutputPath
    $repositoryRoot = Normalize-PathValue (Join-Path $PSScriptRoot "..")
    if ([string]::IsNullOrWhiteSpace($LogPath)) {
        $LogPath = Join-Path (Split-Path -Parent $resolvedOutput) "ETLens_Reporting_Demo.d4-build.log"
    }
    $resolvedLog = Normalize-PathValue $LogPath

    if (-not (Test-Path -LiteralPath $resolvedTemplate -PathType Leaf)) { throw "WorkbookTemplate does not exist." }
    if ([System.IO.Path]::GetExtension($resolvedTemplate) -ine ".xlsx") { throw "WorkbookTemplate must use .xlsx." }
    if ([System.IO.Path]::GetExtension($resolvedOutput) -ine ".xlsx") { throw "OutputPath must use .xlsx." }
    if ([System.StringComparer]::OrdinalIgnoreCase.Equals($resolvedTemplate, $resolvedOutput)) { throw "OutputPath must be a copy, not WorkbookTemplate." }
    if (Test-Path -LiteralPath $resolvedOutput) { throw "OutputPath already exists; refusing to overwrite." }
    if ((Test-PathWithin $resolvedOutput $repositoryRoot) -or (Test-PathWithin $resolvedLog $repositoryRoot)) { throw "Output and log must be outside the repository checkout." }
    Assert-NoReparsePoint $resolvedTemplate
    Assert-NoReparsePoint (Split-Path -Parent $resolvedOutput)
    Assert-NoReparsePoint (Split-Path -Parent $resolvedLog)

    $outputParent = Split-Path -Parent $resolvedOutput
    $logParent = Split-Path -Parent $resolvedLog
    if (-not (Test-Path -LiteralPath $outputParent -PathType Container)) { New-Item -ItemType Directory -Path $outputParent -Force | Out-Null }
    if (-not (Test-Path -LiteralPath $logParent -PathType Container)) { New-Item -ItemType Directory -Path $logParent -Force | Out-Null }
    if (Test-Path -LiteralPath $resolvedLog) { throw "LogPath already exists; refusing to overwrite." }
    $validatedLogPath = $resolvedLog

    Copy-Item -LiteralPath $resolvedTemplate -Destination $resolvedOutput -Force:$false
    Write-Log "Copied the accepted D3 technical workbook to the D4 output path."

    $manifestPath = Join-Path $repositoryRoot "power-query\manifest.json"
    if (-not (Test-Path -LiteralPath $manifestPath -PathType Leaf)) { throw "Power Query manifest.json was not found." }
    $manifest = Get-Content -LiteralPath $manifestPath -Raw -Encoding UTF8 | ConvertFrom-Json

    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $workbook = $excel.Workbooks.Open($resolvedOutput)

    $manifestNames = @($manifest.query_order | ForEach-Object { [string]$_.name })
    $actualNames = @()
    foreach ($query in @($workbook.Queries)) { $actualNames += [string]$query.Name }
    if ($actualNames.Count -ne $manifestNames.Count -or (@($manifestNames | Where-Object { $_ -notin $actualNames }).Count -gt 0)) {
        throw "The copied workbook does not contain the accepted 11-query manifest."
    }
    Write-Log "Verified the accepted Power Query graph: $($actualNames.Count) queries, no M formula changes."

    $factCandidates = @()
    foreach ($sheet in @($workbook.Worksheets)) {
        foreach ($table in @($sheet.ListObjects)) {
            if ([string]::Equals([string]$table.Name, "tbl_fact_Operations", [System.StringComparison]::OrdinalIgnoreCase) -or
                [string]::Equals([string]$table.Name, "fact_Operations", [System.StringComparison]::OrdinalIgnoreCase)) {
                $factCandidates += $table
            }
        }
    }
    if ($factCandidates.Count -ne 1) { throw "Expected exactly one physical fact_Operations table; found $($factCandidates.Count)." }
    $factTable = $factCandidates[0]
    $factTableName = [string]$factTable.Name
    $factSheet = $factTable.Parent
    if ([string]$factSheet.Name -eq "Data") {
        try {
            $existingSnapshot = $workbook.Worksheets.Item("Snapshot")
            if ($existingSnapshot -ne $factSheet -and $existingSnapshot.ListObjects.Count -gt 0) { throw "A separate populated Snapshot sheet already exists." }
            if ($existingSnapshot -ne $factSheet) { $existingSnapshot.Name = "D4_TechnicalSnapshot" }
        }
        catch {
            if ($_.Exception.Message -like "A separate populated Snapshot sheet*") { throw }
        }
        $factSheet.Name = "Snapshot"
    }
    $factSheet.Visible = -1
    try { $factTable.TableStyle = "TableStyleMedium4" } catch { }
    $factTable.ShowAutoFilter = $true
    Write-Log "Verified the single physical snapshot table '$factTableName'; its technical sheet will remain hidden."

    $dashboard = Get-OrCreateWorksheet $workbook "Dashboard"
    $weekly = Get-OrCreateWorksheet $workbook "Weekly"
    $dataView = Get-OrCreateWorksheet $workbook "Data"
    $quality = Get-OrCreateWorksheet $workbook "Quality"
    $settings = Get-OrCreateWorksheet $workbook "Settings"
    if ($dataView -eq $factSheet) { throw "Data must be a presentation sheet separate from the physical snapshot." }
    if ($dataView.ListObjects.Count -gt 0) { throw "Data presentation sheet must not contain a second physical table." }
    foreach ($presentationSheet in @($dashboard, $weekly, $dataView, $quality)) { Clear-PresentationSheet $presentationSheet }

    $darkGreen = Rgb 31 77 58
    $midGreen = Rgb 75 125 96
    $lightGreen = Rgb 224 238 229
    $paleGreen = Rgb 242 248 243
    $ink = Rgb 35 48 43
    $muted = Rgb 93 108 101
    $white = Rgb 255 255 255
    $warning = Rgb 255 243 205
    $errorFill = Rgb 255 232 232

    # Data is a formula-only presentation view over FACT rows. The physical
    # snapshot table remains on its original technical sheet and is hidden at
    # the end of the build; no second Power Query load is created.
    $dataView.Range("A1:AE1000").Font.Name = "Aptos"
    $dataView.Range("A1:AE1000").Font.Color = $ink
    Set-MergedText $dataView "A1:AE1" "Integrated FACT records" 18 $white $darkGreen $true | Out-Null
    Set-MergedText $dataView "A2:AE2" "Read-only presentation view of the authoritative snapshot. Use Refresh All to update it." 10 $muted $paleGreen $false | Out-Null
    $factColumns = @(
        "RecordType", "SnapshotId", "EvaluationTimestampUtc", "Status", "Severity", "Code", "Message",
        "SourceFile", "SourceRow", "Plant", "WeekStart", "PlannedUnits", "ProducedUnits", "ScrapUnits", "GoodUnits",
        "MetricLevel", "MetricScope", "PlannedTotal", "ProducedTotal", "ScrapTotal", "GoodTotal", "Attainment", "ScrapRate",
        "FileCount", "RowCount", "WeekCount", "FirstWeek", "LastWeek", "DiagnosticCount", "ErrorCount", "WarningCount"
    )
    for ($i = 0; $i -lt $factColumns.Count; $i++) {
        $dataView.Cells.Item(3, $i + 1).Value2 = $factColumns[$i]
    }
    $dataView.Range("A3:AE3").Font.Bold = $true
    $dataView.Range("A3:AE3").Font.Color = $white
    $dataView.Range("A3:AE3").Interior.Color = $midGreen
    $factFilter = $factTableName + '[RecordType]="FACT"'
    foreach ($column in $factColumns) {
        $columnIndex = [array]::IndexOf($factColumns, $column) + 1
        Set-Formula $dataView.Cells.Item(4, $columnIndex) ('=IFERROR(FILTER(' + $factTableName + '[' + $column + '],' + $factFilter + '),"")')
    }
    $dataView.Range("K4:K1000").NumberFormat = "yyyy-mm-dd"
    $dataView.Range("V4:W1000").NumberFormat = "0.00%"
    $dataView.Range("A3:AE1000").AutoFilter()
    $dataView.Range("A3:AE1000").Columns.AutoFit()
    $dataView.Columns.Item(7).ColumnWidth = 48
    $dataView.Columns.Item(8).ColumnWidth = 24

    # Weekly history is formula-driven from the one authoritative table. New
    # weeks therefore appear after Refresh All without another integration path.
    $weekly.Range("A1:S200").Font.Name = "Aptos"
    $weekly.Range("A1:S200").Font.Color = $ink
    Set-MergedText $weekly "A1:J1" "Weekly organization performance" 18 $white $darkGreen $true | Out-Null
    Set-MergedText $weekly "L1:S1" "Plant history" 18 $white $darkGreen $true | Out-Null
    $orgHeaders = @("WeekStart", "ISO Week", "Planned Units", "Produced Units", "Scrap Units", "Good Units", "Production Attainment", "Scrap Rate", "Attainment Target", "Scrap Target")
    for ($i = 0; $i -lt $orgHeaders.Count; $i++) { $weekly.Cells.Item(4, $i + 1).Value2 = $orgHeaders[$i] }
    $plantHeaders = @("WeekStart", "Plant", "Planned Units", "Produced Units", "Scrap Units", "Good Units", "Production Attainment", "Scrap Rate")
    for ($i = 0; $i -lt $plantHeaders.Count; $i++) { $weekly.Cells.Item(4, $i + 12).Value2 = $plantHeaders[$i] }
    foreach ($headerRange in @($weekly.Range("A4:J4"), $weekly.Range("L4:S4"))) {
        $headerRange.Font.Bold = $true
        $headerRange.Font.Color = $white
        $headerRange.Interior.Color = $midGreen
    }
    $weekFilter = '(' + $factTableName + '[RecordType]="AGGREGATE")*(' + $factTableName + '[MetricScope]="Organization")'
    Set-Formula $weekly.Range("A5") ('=IFERROR(SORT(UNIQUE(FILTER(' + $factTableName + '[WeekStart],' + $weekFilter + '))),"")')
    Set-Formula $weekly.Range("B5") '=IF(A5#="","","W"&ISOWEEKNUM(A5#)&" / "&YEAR(A5#))'
    $sumColumns = @(@("C", "PlannedTotal"), @("D", "ProducedTotal"), @("E", "ScrapTotal"), @("F", "GoodTotal"))
    foreach ($pair in $sumColumns) {
        $column = $pair[0]
        $source = $pair[1]
        Set-Formula $weekly.Range("$column`5") ('=IF(A5#="","",SUMIFS(' + $factTableName + '[' + $source + '],' + $factTableName + '[RecordType],"AGGREGATE",' + $factTableName + '[MetricScope],"Organization",' + $factTableName + '[WeekStart],A5#))')
    }
    Set-Formula $weekly.Range("G5") ('=LET(keys,A5#,dates,FILTER(' + $factTableName + '[WeekStart],' + $weekFilter + '),values,FILTER(IF(' + $factTableName + '[Attainment]="","N/A",' + $factTableName + '[Attainment]),' + $weekFilter + '),IFERROR(XLOOKUP(keys,dates,values),"N/A"))')
    Set-Formula $weekly.Range("H5") ('=LET(keys,A5#,dates,FILTER(' + $factTableName + '[WeekStart],' + $weekFilter + '),values,FILTER(IF(' + $factTableName + '[ScrapRate]="","N/A",' + $factTableName + '[ScrapRate]),' + $weekFilter + '),IFERROR(XLOOKUP(keys,dates,values),"N/A"))')
    Set-Formula $weekly.Range("I5") '=IF(A5#="","",1)'
    Set-Formula $weekly.Range("J5") '=IF(A5#="","",0.03)'
    $plantFilter = '(' + $factTableName + '[RecordType]="AGGREGATE")*(' + $factTableName + '[MetricScope]<>"Organization")'
    $plantColumns = @(@("L", "WeekStart"), @("M", "MetricScope"), @("N", "PlannedTotal"), @("O", "ProducedTotal"), @("P", "ScrapTotal"), @("Q", "GoodTotal"), @("R", "Attainment"), @("S", "ScrapRate"))
    foreach ($pair in $plantColumns) {
        if ($pair[1] -in @("Attainment", "ScrapRate")) {
            Set-Formula $weekly.Range("$($pair[0])`5") ('=LET(values,FILTER(IF(' + $factTableName + '[' + $pair[1] + ']="","N/A",' + $factTableName + '[' + $pair[1] + ']),' + $plantFilter + '),IFERROR(values,"N/A"))')
        }
        else {
            Set-Formula $weekly.Range("$($pair[0])`5") ('=IFERROR(FILTER(' + $factTableName + '[' + $pair[1] + '],' + $plantFilter + '),"")')
        }
    }
    $weekly.Range("A5:A200").NumberFormat = "yyyy-mm-dd"
    $weekly.Range("L5:L200").NumberFormat = "yyyy-mm-dd"
    $weekly.Range("G5:J200").NumberFormat = "0.00%"
    $weekly.Range("R5:S200").NumberFormat = "0.00%"
    $weekly.Range("A4:S200").Columns.AutoFit()
    $weekly.Range("A4:S4").AutoFilter()
    Set-WorkbookName $workbook "WeeklyWeeks" '=Weekly!$A$5#'
    Set-WorkbookName $workbook "WeeklyAttainment" '=Weekly!$G$5#'
    Set-WorkbookName $workbook "WeeklyAttainmentTarget" '=Weekly!$I$5#'
    Set-WorkbookName $workbook "WeeklyScrap" '=Weekly!$H$5#'
    Set-WorkbookName $workbook "WeeklyScrapTarget" '=Weekly!$J$5#'
    # Excel COM accepts the workbook name reliably when it points to a
    # worksheet spill range rather than embedding VSTACK directly in Names.Add.
    $weekly.Range("AA5:AA1000").ClearContents()
    Set-Formula $weekly.Range("AA5") '=VSTACK("Latest available week",A5#)'
    $weekly.Columns.Item(27).Hidden = $true
    Set-WorkbookName $workbook "WeekOptions" '=Weekly!$AA$5#'
    Set-Formula $weekly.Range("AB5") '=IF(Dashboard!$B$7="Latest available week",IFERROR(MAX(FILTER(Weekly!$A$5#,Weekly!$A$5#<>"")),""),IFERROR(Dashboard!$B$7,""))'
    $weekly.Columns.Item("AB").Hidden = $true
    Set-WorkbookName $workbook "SelectedWeek" '=Weekly!$AB$5'

    # Quality is sourced from the STATUS and DIAGNOSTIC rows in the same table.
    $quality.Range("A1:F200").Font.Name = "Aptos"
    $quality.Range("A1:F200").Font.Color = $ink
    Set-MergedText $quality "A1:F1" "Refresh quality" 18 $white $darkGreen $true | Out-Null
    $qualityLabels = @("Latest available snapshot status", "Evaluation timestamp (UTC)", "File count", "Row count", "Week count", "Error count", "Warning count", "Diagnostic count")
    for ($i = 0; $i -lt $qualityLabels.Count; $i++) {
        $quality.Cells.Item($i + 3, 1).Value2 = $qualityLabels[$i]
        $quality.Cells.Item($i + 3, 1).Font.Bold = $true
        $quality.Cells.Item($i + 3, 1).Interior.Color = $paleGreen
    }
    $statusFilter = $factTableName + '[RecordType]="STATUS"'
    $statusFields = @("Status", "EvaluationTimestampUtc", "FileCount", "RowCount", "WeekCount", "ErrorCount", "WarningCount", "DiagnosticCount")
    for ($i = 0; $i -lt $statusFields.Count; $i++) {
        Set-Formula $quality.Range("B$($i + 3)") ('=IFERROR(INDEX(FILTER(' + $factTableName + '[' + $statusFields[$i] + '],' + $statusFilter + '),1),"N/A")')
    }
    $diagnosticHeaders = @("Severity", "Code", "Message", "Source file")
    for ($i = 0; $i -lt $diagnosticHeaders.Count; $i++) { $quality.Cells.Item(13, $i + 1).Value2 = $diagnosticHeaders[$i] }
    $quality.Range("A13:D13").Font.Bold = $true
    $quality.Range("A13:D13").Font.Color = $white
    $quality.Range("A13:D13").Interior.Color = $midGreen
    $diagnosticFilter = $factTableName + '[RecordType]="DIAGNOSTIC"'
    $diagnosticFields = @(@("A14", "Severity"), @("B14", "Code"), @("C14", "Message"), @("D14", "SourceFile"))
    foreach ($pair in $diagnosticFields) {
        Set-Formula $quality.Range($pair[0]) ('=IFERROR(FILTER(' + $factTableName + '[' + $pair[1] + '],' + $diagnosticFilter + '),"")')
    }
    Set-MergedText $quality "F13:M16" "A failed refresh may leave previously saved data in the workbook. Review the Refresh All result and the snapshot status before using KPI values." 11 $muted $warning $false | Out-Null
    $quality.Range("A1:M200").Columns.AutoFit()
    $quality.Columns.Item(3).ColumnWidth = 48
    $quality.Columns.Item(4).ColumnWidth = 24

    # Settings retains the existing cfg_Settings table and adds only a concise
    # operator guide in unused cells.
    $settingsTable = Get-ListObjectByName $workbook "cfg_Settings"
    if ($null -eq $settingsTable) { throw "cfg_Settings was not found in the copied technical workbook." }
    $settings.Range("E2:F2").Merge()
    $settings.Range("E2").Value2 = "Refresh instructions"
    $settings.Range("E2:F2").Font.Bold = $true
    $settings.Range("E2:F2").Font.Color = $white
    $settings.Range("E2:F2").Interior.Color = $darkGreen
    $instructions = @(
        "1. Set the source folder.",
        "2. Place the three source workbooks in that folder.",
        "3. Select Data → Refresh All.",
        "4. Review the snapshot status and reporting period.",
        "The dashboard uses the latest available snapshot timestamp; it does not use NOW()."
    )
    for ($i = 0; $i -lt $instructions.Count; $i++) { $settings.Cells.Item($i + 3, 5).Value2 = $instructions[$i] }
    $settings.Range("E3:F7").WrapText = $true
    $settings.Columns.Item(5).ColumnWidth = 42
    $settings.Columns.Item(6).ColumnWidth = 18

    # Dashboard presentation layer.
    $dashboard.Range("A1:P50").Font.Name = "Aptos"
    $dashboard.Range("A1:P50").Font.Color = $ink
    $dashboard.Range("A1:P50").Interior.Color = $white
    Set-MergedText $dashboard "B2:P2" "ETLens — Weekly Operations Performance" 24 $white $darkGreen $true | Out-Null
    Set-MergedText $dashboard "B3:P3" "Manufacturing Reporting Automation Demo" 12 $muted $paleGreen $false | Out-Null
    $dashboard.Range("B6").Value2 = "Reporting period"
    $dashboard.Range("B6").Font.Bold = $true
    $dashboard.Range("B7").NumberFormat = "yyyy-mm-dd"
    $dashboard.Range("B7").Value2 = "Latest available week"
    Set-ListValidation $dashboard.Range("B7") "=WeekOptions"
    Set-Formula $dashboard.Range("D7") '=IF(SelectedWeek="","N/A","W"&ISOWEEKNUM(SelectedWeek)&" · "&YEAR(SelectedWeek))'
    $dashboard.Range("D7").Font.Bold = $true
    $dashboard.Range("H6").Value2 = "Snapshot status"
    $dashboard.Range("H6").Font.Bold = $true
    Set-Formula $dashboard.Range("H7") '=Quality!$B$3'
    $dashboard.Range("H7").Font.Bold = $true
    $dashboard.Range("H7").Font.Color = $midGreen
    $dashboard.Range("H8").Value2 = "Last successful refresh (UTC)"
    $dashboard.Range("H8").Font.Bold = $true
    Set-Formula $dashboard.Range("H9") '=IF(OR(Quality!$B$3="VALID",Quality!$B$3="WARNING"),Quality!$B$4,"N/A")'
    $dashboard.Range("H9").Font.Color = $muted
    Set-MergedText $dashboard "J6:P7" "Select a week to update the KPI cards and plant comparison." 10 $muted $paleGreen $false | Out-Null

    $cardRanges = @(@("B10:D12", "Production Attainment (%)"), @("F10:H12", "Scrap Rate (%)"), @("J10:L12", "Produced Units"), @("N10:P12", "Good Units"))
    foreach ($card in $cardRanges) {
        $range = Set-MergedText $dashboard $card[0] $card[1] 11 $white $midGreen $true
        $range.Borders.LineStyle = 1
        $range.Borders.Color = $lightGreen
    }
    $valueRanges = @("B13:D14", "F13:H14", "J13:L14", "N13:P14")
    $cardFormulas = @(
        '=IF(OR(Quality!$B$3="INVALID",Quality!$B$3="N/A",SelectedWeek=""),"N/A",IFERROR(XLOOKUP(SelectedWeek,Weekly!$A$5#,Weekly!$G$5#),"N/A"))',
        '=IF(OR(Quality!$B$3="INVALID",Quality!$B$3="N/A",SelectedWeek=""),"N/A",IFERROR(XLOOKUP(SelectedWeek,Weekly!$A$5#,Weekly!$H$5#),"N/A"))',
        '=IF(OR(Quality!$B$3="INVALID",Quality!$B$3="N/A",SelectedWeek=""),"N/A",IFERROR(XLOOKUP(SelectedWeek,Weekly!$A$5#,Weekly!$D$5#),"N/A"))',
        '=IF(OR(Quality!$B$3="INVALID",Quality!$B$3="N/A",SelectedWeek=""),"N/A",IFERROR(XLOOKUP(SelectedWeek,Weekly!$A$5#,Weekly!$F$5#),"N/A"))'
    )
    for ($i = 0; $i -lt $valueRanges.Count; $i++) {
        $range = Set-MergedText $dashboard $valueRanges[$i] "" 24 $darkGreen $paleGreen $true
        Set-Formula $range $cardFormulas[$i]
        $range.NumberFormat = if ($i -lt 2) { "0.00%" } else { "#,##0" }
        $range.Borders.LineStyle = 1
        $range.Borders.Color = $lightGreen
    }
    $dashboard.Range("B16:D16").Merge(); $dashboard.Range("B16").Value2 = "Target: 100.00%"
    $dashboard.Range("F16:H16").Merge(); $dashboard.Range("F16").Value2 = "Target: maximum 3.00%"
    $dashboard.Range("J16:L16").Merge(); $dashboard.Range("J16").Value2 = "Planned units"
    $dashboard.Range("N16:P16").Merge(); $dashboard.Range("N16").Value2 = "Scrap units"
    $dashboard.Range("J17:L17").Merge()
    $dashboard.Range("N17:P17").Merge()
    Set-Formula $dashboard.Range("J17:L17") '=IFERROR(XLOOKUP(SelectedWeek,Weekly!$A$5#,Weekly!$C$5#),"N/A")'
    Set-Formula $dashboard.Range("N17:P17") '=IFERROR(XLOOKUP(SelectedWeek,Weekly!$A$5#,Weekly!$E$5#),"N/A")'
    foreach ($range in @($dashboard.Range("B16:P17"))) { $range.Font.Color = $muted; $range.Font.Size = 10 }
    $dashboard.Range("J17:L17").NumberFormat = "#,##0"
    $dashboard.Range("N17:P17").NumberFormat = "#,##0"

    $plantHeaders = @("Plant", "Production Attainment", "Scrap Rate", "Produced Units", "Good Units")
    for ($i = 0; $i -lt $plantHeaders.Count; $i++) { $dashboard.Cells.Item(20, $i + 2).Value2 = $plantHeaders[$i] }
    $dashboard.Range("B20:F20").Font.Bold = $true
    $dashboard.Range("B20:F20").Font.Color = $white
    $dashboard.Range("B20:F20").Interior.Color = $midGreen
    $plantsTable = Get-ListObjectByName $workbook "cfg_Plants"
    if ($null -eq $plantsTable) { throw "cfg_Plants was not found in the copied technical workbook." }
    $plantNames = @()
    for ($row = 1; $row -le $plantsTable.DataBodyRange.Rows.Count; $row++) { $plantNames += [string]$plantsTable.DataBodyRange.Cells.Item($row, 1).Value2 }
    if ($plantNames.Count -eq 0) { throw "cfg_Plants has no plants." }
    for ($i = 0; $i -lt $plantNames.Count; $i++) {
        $row = $i + 21
        $dashboard.Cells.Item($row, 2).Value2 = $plantNames[$i]
        $plantExists = 'COUNTIFS(' + $factTableName + '[RecordType],"AGGREGATE",' + $factTableName + '[MetricScope],$B' + $row + ',' + $factTableName + '[WeekStart],SelectedWeek)'
        $attainmentMatches = '(' + $factTableName + '[RecordType]="AGGREGATE")*(' + $factTableName + '[MetricScope]=$B' + $row + ')*(' + $factTableName + '[WeekStart]=SelectedWeek)'
        $scrapMatches = $attainmentMatches
        Set-Formula $dashboard.Range("C$row") ('=IF(OR(Quality!$B$3="INVALID",Quality!$B$3="N/A",SelectedWeek=""),"N/A",IF(' + $plantExists + '=0,"N/A",IF(COUNTIFS(' + $factTableName + '[RecordType],"AGGREGATE",' + $factTableName + '[MetricScope],$B' + $row + ',' + $factTableName + '[WeekStart],SelectedWeek,' + $factTableName + '[Attainment],"")>0,"N/A",IFERROR(XLOOKUP(1,' + $attainmentMatches + ',' + $factTableName + '[Attainment]),"N/A"))))')
        Set-Formula $dashboard.Range("D$row") ('=IF(OR(Quality!$B$3="INVALID",Quality!$B$3="N/A",SelectedWeek=""),"N/A",IF(' + $plantExists + '=0,"N/A",IF(COUNTIFS(' + $factTableName + '[RecordType],"AGGREGATE",' + $factTableName + '[MetricScope],$B' + $row + ',' + $factTableName + '[WeekStart],SelectedWeek,' + $factTableName + '[ScrapRate],"")>0,"N/A",IFERROR(XLOOKUP(1,' + $scrapMatches + ',' + $factTableName + '[ScrapRate]),"N/A"))))')
        Set-Formula $dashboard.Range("E$row") ('=IF(OR(Quality!$B$3="INVALID",Quality!$B$3="N/A",SelectedWeek=""),"N/A",IF(' + $plantExists + '=0,"N/A",IFERROR(SUMIFS(' + $factTableName + '[ProducedTotal],' + $factTableName + '[RecordType],"AGGREGATE",' + $factTableName + '[MetricScope],$B' + $row + ',' + $factTableName + '[WeekStart],SelectedWeek),"N/A")))')
        Set-Formula $dashboard.Range("F$row") ('=IF(OR(Quality!$B$3="INVALID",Quality!$B$3="N/A",SelectedWeek=""),"N/A",IF(' + $plantExists + '=0,"N/A",IFERROR(SUMIFS(' + $factTableName + '[GoodTotal],' + $factTableName + '[RecordType],"AGGREGATE",' + $factTableName + '[MetricScope],$B' + $row + ',' + $factTableName + '[WeekStart],SelectedWeek),"N/A")))')
    }
    $dashboard.Range("C21:D40").NumberFormat = "0.00%"
    $dashboard.Range("E21:F40").NumberFormat = "#,##0"
    $dashboard.Range("B20:F40").Borders.LineStyle = 1
    $dashboard.Range("B20:F40").Borders.Color = $lightGreen
    try {
        $badAttainment = $dashboard.Range("C21:C40").FormatConditions.Add(1, 6, "=1")
        $badAttainment.Interior.Color = $errorFill
        $badScrap = $dashboard.Range("D21:D40").FormatConditions.Add(1, 5, "=0.03")
        $badScrap.Interior.Color = $errorFill
    }
    catch { Write-Log "Conditional formatting could not be added; KPI formulas remain unchanged." }

    $chartObjects = $dashboard.ChartObjects()
    $attainmentChart = $chartObjects.Add(30, 470, 510, 280).Chart
    $attainmentChart.ChartType = 4
    $attainmentChart.HasTitle = $true
    $attainmentChart.ChartTitle.Text = "Production Attainment — weekly trend"
    $attainmentChart.HasLegend = $true
    $series = $attainmentChart.SeriesCollection().NewSeries()
    $series.Name = "Production Attainment"
    Set-ChartSeries $series $workbook.Name "WeeklyWeeks" "WeeklyAttainment" '=Weekly!$A$5:$A$200' '=Weekly!$G$5:$G$200'
    $series.Format.Line.ForeColor.RGB = $darkGreen
    $series.Format.Line.Weight = 2.25
    $series = $attainmentChart.SeriesCollection().NewSeries()
    $series.Name = "Target 100%"
    Set-ChartSeries $series $workbook.Name "WeeklyWeeks" "WeeklyAttainmentTarget" '=Weekly!$A$5:$A$200' '=Weekly!$I$5:$I$200'
    $series.Format.Line.ForeColor.RGB = $midGreen
    $series.Format.Line.DashStyle = 4
    $attainmentChart.Axes(2).TickLabels.NumberFormat = "0%"

    $scrapChart = $chartObjects.Add(570, 470, 510, 280).Chart
    $scrapChart.ChartType = 4
    $scrapChart.HasTitle = $true
    $scrapChart.ChartTitle.Text = "Scrap Rate — weekly trend"
    $scrapChart.HasLegend = $true
    $series = $scrapChart.SeriesCollection().NewSeries()
    $series.Name = "Scrap Rate"
    Set-ChartSeries $series $workbook.Name "WeeklyWeeks" "WeeklyScrap" '=Weekly!$A$5:$A$200' '=Weekly!$H$5:$H$200'
    $series.Format.Line.ForeColor.RGB = $darkGreen
    $series.Format.Line.Weight = 2.25
    $series = $scrapChart.SeriesCollection().NewSeries()
    $series.Name = "Target maximum 3%"
    Set-ChartSeries $series $workbook.Name "WeeklyWeeks" "WeeklyScrapTarget" '=Weekly!$A$5:$A$200' '=Weekly!$J$5:$J$200'
    $series.Format.Line.ForeColor.RGB = $midGreen
    $series.Format.Line.DashStyle = 4
    $scrapChart.Axes(2).TickLabels.NumberFormat = "0%"

    Set-MergedText $dashboard "B43:P45" "Refresh transparency: the dashboard displays the evaluation timestamp carried by the latest available snapshot. A failed refresh can leave previously saved data in the workbook; check the Refresh All result and Quality before relying on KPI values." 10 $muted $warning $false | Out-Null
    $dashboard.Columns.Item(1).ColumnWidth = 3
    foreach ($column in 2..16) { $dashboard.Columns.Item($column).ColumnWidth = 13 }
    $dashboard.Rows.Item(2).RowHeight = 34
    $dashboard.Rows.Item(3).RowHeight = 23

    # Required visible order, with all remaining technical sheets hidden but
    # available through Excel's Unhide command.
    $dashboard.Move($workbook.Worksheets.Item(1))
    $weekly.Move($workbook.Worksheets.Item(2))
    $dataView.Move($workbook.Worksheets.Item(3))
    $quality.Move($workbook.Worksheets.Item(4))
    $settings.Move($workbook.Worksheets.Item(5))
    $visibleNames = @("Dashboard", "Weekly", "Data", "Quality", "Settings")
    foreach ($sheet in @($workbook.Worksheets)) {
        if ($sheet.Name -in $visibleNames) {
            $sheet.Visible = -1
            $sheet.Tab.Color = $midGreen
        }
        else {
            $sheet.Visible = 0
        }
    }
    foreach ($sheetName in $visibleNames) {
        $sheet = $workbook.Worksheets.Item($sheetName)
        $sheet.Activate()
        try { $excel.ActiveWindow.DisplayGridlines = $false } catch { }
    }
    $factSheet.Visible = 0
    $dashboard.Activate()
    $workbook.Save()
    Write-Log "D4 dashboard build completed. Output is a copied workbook; native Refresh All and visual acceptance remain operator gates."
}
catch {
    $exitCode = 1
    if (-not [string]::IsNullOrWhiteSpace($validatedLogPath)) {
        try { Write-Log "ERROR: $($_.Exception.ToString())" } catch { }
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

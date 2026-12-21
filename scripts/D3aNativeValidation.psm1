Set-StrictMode -Version Latest

function Convert-ComVector {
    param([object]$Value)
    if ($null -eq $Value) { return @() }
    if (-not $Value.GetType().IsArray) { return @($Value) }
    $array = $Value
    if ($array.Rank -eq 1) {
        $lower = $array.GetLowerBound(0)
        $upper = $array.GetUpperBound(0)
        $items = for ($index = $lower; $index -le $upper; $index++) { $array.GetValue($index) }
    }
    elseif ($array.Rank -eq 2) {
        $row = $array.GetLowerBound(0)
        $lower = $array.GetLowerBound(1)
        $upper = $array.GetUpperBound(1)
        $items = for ($column = $lower; $column -le $upper; $column++) { $array.GetValue($row, $column) }
    }
    else {
        throw "Unsupported COM array rank $($array.Rank)."
    }
    return @($items)
}

function Get-RecordValue {
    param([object]$Record, [string]$Name)
    foreach ($property in $Record.PSObject.Properties) {
        if ([string]::Equals($property.Name, $Name, [System.StringComparison]::OrdinalIgnoreCase)) {
            return $property.Value
        }
    }
    return $null
}

function ConvertTo-PreservedJsonObject {
    param([object]$Value)
    if ($null -eq $Value) { return $null }
    if ($Value -is [System.Collections.IDictionary]) {
        $result = [ordered]@{}
        foreach ($key in $Value.Keys) { $result[[string]$key] = ConvertTo-PreservedJsonObject $Value[$key] }
        return [pscustomobject]$result
    }
    if ($Value -is [System.Collections.IList] -and $Value -isnot [string]) {
        $items = @($Value | ForEach-Object { ConvertTo-PreservedJsonObject $_ })
        return $items
    }
    return $Value
}

function ConvertFrom-JsonPreservingDates {
    param([Parameter(Mandatory = $true)][string]$Json)
    $convertCommand = Get-Command ConvertFrom-Json -CommandType Cmdlet -ErrorAction Stop
    if ($convertCommand.Parameters.ContainsKey("DateKind")) {
        # PowerShell 7.5+; retain the exact UTC string instead of creating a
        # DateTime/DateTimeOffset during JSON deserialization.
        return ConvertFrom-Json -InputObject $Json -DateKind String
    }

    # Windows PowerShell 5.1 has no -DateKind. JavaScriptSerializer keeps ISO
    # timestamp strings as strings, so it is the compatible fail-closed path.
    try {
        Add-Type -AssemblyName System.Web.Extensions -ErrorAction Stop
        $serializer = New-Object System.Web.Script.Serialization.JavaScriptSerializer
        return ConvertTo-PreservedJsonObject ($serializer.DeserializeObject($Json))
    }
    catch {
        throw "JSON timestamp preservation requires PowerShell 7.5+ (-DateKind String) or Windows PowerShell with System.Web.Extensions. $($_.Exception.Message)"
    }
}

function Normalize-ExcelDate {
    param([object]$Value, [bool]$Date1904 = $false)
    if ($null -eq $Value -or $Value -is [System.DBNull]) { return $null }
    if ($Value -is [datetime]) { return $Value.ToString("yyyy-MM-dd", [Globalization.CultureInfo]::InvariantCulture) }
    if ($Value -is [double] -or $Value -is [decimal] -or $Value -is [int] -or $Value -is [long]) {
        $serial = [double]$Value
        $origin = if ($Date1904) { [datetime]::new(1904, 1, 1) } else { [datetime]::new(1899, 12, 30) }
        # Excel's 1900 system contains the historical serial-60 leap-day bug.
        $days = if (-not $Date1904 -and $serial -gt 0 -and $serial -lt 60) { $serial + 1 } else { $serial }
        return $origin.AddDays($days).ToString("yyyy-MM-dd", [Globalization.CultureInfo]::InvariantCulture)
    }
    $parsed = [datetime]::MinValue
    if ([datetime]::TryParse([string]$Value, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeLocal, [ref]$parsed)) {
        return $parsed.ToString("yyyy-MM-dd", [Globalization.CultureInfo]::InvariantCulture)
    }
    throw "Unable to normalize Excel date value '$Value'."
}

function Get-CodeSet {
    param([object[]]$Records, [string]$Severity)
    $values = foreach ($record in $Records) {
        if ([string]::Equals([string](Get-RecordValue $record "RecordType"), "DIAGNOSTIC", [System.StringComparison]::OrdinalIgnoreCase) -and
            [string]::Equals([string](Get-RecordValue $record "Severity"), $Severity, [System.StringComparison]::OrdinalIgnoreCase)) {
            [string](Get-RecordValue $record "Code")
        }
    }
    return @($values | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Sort-Object -Unique)
}

function Compare-StringSets {
    param([object[]]$Actual, [object[]]$Expected)
    $actualSet = @($Actual | ForEach-Object { [string]$_ } | Sort-Object -Unique)
    $expectedSet = @($Expected | ForEach-Object { [string]$_ } | Sort-Object -Unique)
    if ($actualSet.Count -ne $expectedSet.Count) { return $false }
    for ($index = 0; $index -lt $actualSet.Count; $index++) {
        if ($actualSet[$index] -ne $expectedSet[$index]) { return $false }
    }
    return $true
}

function Assert-NullableNumber {
    param([object]$Actual, [object]$Expected, [string]$Label, [double]$Tolerance = 1e-12)
    $actualNull = $null -eq $Actual -or $Actual -is [System.DBNull] -or ($Actual -is [string] -and [string]::IsNullOrWhiteSpace($Actual))
    $expectedNull = $null -eq $Expected
    if ($actualNull -or $expectedNull) {
        if ($actualNull -ne $expectedNull) { throw "$Label null/value mismatch." }
        return
    }
    $actualNumber = [double]$Actual
    $expectedNumber = [double]$Expected
    if ([double]::IsNaN($actualNumber) -or [double]::IsInfinity($actualNumber) -or [double]::IsNaN($expectedNumber) -or [double]::IsInfinity($expectedNumber)) { throw "$Label must be finite." }
    if ([math]::Abs($actualNumber - $expectedNumber) -gt $Tolerance) { throw "$Label numeric mismatch." }
}

function Assert-NonNegativeInteger {
    param([object]$Value, [string]$Label)
    if ($null -eq $Value -or $Value -is [System.DBNull] -or ($Value -is [string] -and [string]::IsNullOrWhiteSpace($Value))) { throw "$Label is null." }
    $number = [double]$Value
    if ([double]::IsNaN($number) -or [double]::IsInfinity($number) -or $number -lt 0 -or $number -ne [math]::Truncate($number)) { throw "$Label must be a finite non-negative integer." }
    return [int64]$number
}

function Assert-KpiOracle {
    param([object[]]$Records, [object]$ExpectedScenario, [bool]$Date1904 = $false)
    if ($null -eq $ExpectedScenario) { throw "No independent KPI oracle exists for this scenario." }

    $expectedFacts = @($ExpectedScenario.facts)
    $actualFacts = @($Records | Where-Object { [string]::Equals([string](Get-RecordValue $_ "RecordType"), "FACT", [System.StringComparison]::OrdinalIgnoreCase) })
    if ($actualFacts.Count -ne $expectedFacts.Count) { throw "FACT oracle count mismatch." }
    $actualFactByKey = @{}
    foreach ($fact in $actualFacts) {
        $week = Normalize-ExcelDate (Get-RecordValue $fact "WeekStart") $Date1904
        $key = "$week|$([string](Get-RecordValue $fact 'Plant'))"
        if ($actualFactByKey.ContainsKey($key)) { throw "Duplicate FACT key $key." }
        $actualFactByKey[$key] = $fact
    }
    foreach ($expected in $expectedFacts) {
        $key = "$($expected.WeekStart)|$($expected.Plant)"
        if (-not $actualFactByKey.ContainsKey($key)) { throw "Missing FACT key $key." }
        $actual = $actualFactByKey[$key]
        $expectedFile = "plant-$(([string]$expected.Plant).ToLowerInvariant()).xlsx"
        if (-not [string]::Equals([string](Get-RecordValue $actual "SourceFile"), $expectedFile, [System.StringComparison]::OrdinalIgnoreCase)) { throw "FACT $key SourceFile lineage mismatch." }
        foreach ($field in @("PlannedUnits", "ProducedUnits", "ScrapUnits", "GoodUnits")) {
            $actualValue = Get-RecordValue $actual $field
            [void](Assert-NonNegativeInteger $actualValue "FACT $key $field")
            if ([double]$actualValue -ne [double]$expected.$field) { throw "FACT $key $field mismatch." }
        }
    }
    foreach ($fileGroup in @($actualFacts | Group-Object { [string](Get-RecordValue $_ "SourceFile") })) {
        $sourceRows = @($fileGroup.Group | ForEach-Object {
            $sourceRow = Get-RecordValue $_ "SourceRow"
            [void](Assert-NonNegativeInteger $sourceRow "FACT $($fileGroup.Name) SourceRow")
            if ([int64]$sourceRow -lt 1) { throw "FACT $($fileGroup.Name) SourceRow must start at one." }
            [int64]$sourceRow
        } | Sort-Object)
        $expectedRows = @(1..$fileGroup.Count)
        if (-not (Compare-StringSets ($sourceRows | ForEach-Object { [string]$_ }) ($expectedRows | ForEach-Object { [string]$_ }))) { throw "FACT $($fileGroup.Name) SourceRow lineage is not contiguous." }
    }

    foreach ($weekProperty in $ExpectedScenario.weeks.psobject.Properties) {
        $week = $weekProperty.Name
        foreach ($scopeProperty in $weekProperty.Value.psobject.Properties) {
            $scope = $scopeProperty.Name
            $expected = $scopeProperty.Value
            $row = @($Records | Where-Object {
                [string]::Equals([string](Get-RecordValue $_ "RecordType"), "AGGREGATE", [System.StringComparison]::OrdinalIgnoreCase) -and
                (Normalize-ExcelDate (Get-RecordValue $_ "WeekStart") $Date1904) -eq $week -and
                [string]::Equals([string](Get-RecordValue $_ "MetricScope"), $scope, [System.StringComparison]::OrdinalIgnoreCase)
            })
            if ($row.Count -ne 1) { throw "Expected one aggregate for $week/$scope; found $($row.Count)." }
            foreach ($field in @(@("PlannedTotal", "planned"), @("ProducedTotal", "produced"), @("ScrapTotal", "scrap"), @("GoodTotal", "good"))) {
                $actualValue = Get-RecordValue $row[0] $field[0]
                [void](Assert-NonNegativeInteger $actualValue "KPI $week/$scope $($field[0])")
                if ([double]$actualValue -ne [double]$expected.$($field[1])) { throw "KPI $week/$scope $($field[0]) mismatch." }
            }
            Assert-NullableNumber (Get-RecordValue $row[0] "Attainment") $expected.attainment "$week/$scope attainment"
            Assert-NullableNumber (Get-RecordValue $row[0] "ScrapRate") $expected.scrap_rate "$week/$scope scrap rate"
        }
    }
}

function Get-SnapshotIdentity {
    param([object[]]$Records)
    if ($null -eq $Records -or $Records.Count -eq 0) { throw "Snapshot contains no records." }
    $ids = [System.Collections.Generic.List[string]]::new()
    $timestamps = [System.Collections.Generic.List[string]]::new()
    $parsedTimestamps = [System.Collections.Generic.List[datetimeoffset]]::new()
    foreach ($record in $Records) {
        $id = [string](Get-RecordValue $record "SnapshotId")
        $timestamp = [string](Get-RecordValue $record "EvaluationTimestampUtc")
        if ([string]::IsNullOrWhiteSpace($id) -or [string]::IsNullOrWhiteSpace($timestamp)) { throw "Every snapshot record must have a non-empty identity." }
        $parsed = [datetimeoffset]::MinValue
        if (-not [datetimeoffset]::TryParse($timestamp, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$parsed) -or $parsed.Offset -ne [timespan]::Zero) { throw "Every EvaluationTimestampUtc must be a parsable UTC timestamp." }
        $ids.Add($id); $timestamps.Add($timestamp); $parsedTimestamps.Add($parsed.ToUniversalTime())
    }
    $uniqueIds = @($ids | Sort-Object -Unique)
    $uniqueTimestamps = @($timestamps | Sort-Object -Unique)
    $uniqueParsed = @($parsedTimestamps | Sort-Object -Unique)
    if ($uniqueIds.Count -ne 1 -or $uniqueTimestamps.Count -ne 1 -or $uniqueParsed.Count -ne 1) { throw "Snapshot identity is not stable across loaded records." }
    return [pscustomobject]@{ SnapshotId = $uniqueIds[0]; EvaluationTimestampUtc = $uniqueTimestamps[0]; TimestampUtc = $uniqueParsed[0] }
}

function Assert-Snapshot {
    param(
        [object[]]$Records,
        [object]$Expected,
        [object]$KpiExpected,
        [object]$PreviousIdentity,
        [bool]$Date1904 = $false,
        [datetimeoffset]$RefreshStartedUtc = [datetimeoffset]::MinValue,
        [double]$FreshnessToleranceSeconds = 2
    )
    $allowedRecordTypes = @("STATUS", "FACT", "DIAGNOSTIC", "AGGREGATE")
    foreach ($record in $Records) {
        $recordType = [string](Get-RecordValue $record "RecordType")
        if (-not ($allowedRecordTypes -contains $recordType.ToUpperInvariant())) { throw "Unknown RecordType '$recordType'." }
    }
    $statusRows = @($Records | Where-Object { [string]::Equals([string](Get-RecordValue $_ "RecordType"), "STATUS", [System.StringComparison]::OrdinalIgnoreCase) })
    if ($statusRows.Count -ne 1) { throw "Expected exactly one STATUS row; found $($statusRows.Count)." }
    $status = [string](Get-RecordValue $statusRows[0] "Status")
    if ($status -ne [string]$Expected.status) { throw "Status mismatch: $status versus $($Expected.status)." }
    $identity = Get-SnapshotIdentity $Records
    if ($RefreshStartedUtc -ne [datetimeoffset]::MinValue -and $identity.TimestampUtc -lt $RefreshStartedUtc.AddSeconds(-$FreshnessToleranceSeconds)) {
        throw "Snapshot timestamp predates the refresh start beyond the allowed clock tolerance."
    }
    if ($null -ne $PreviousIdentity) {
        if ($identity.SnapshotId -eq $PreviousIdentity.SnapshotId -or $identity.TimestampUtc -le $PreviousIdentity.TimestampUtc) {
            throw "Refresh returned a stale snapshot identity."
        }
    }
    $errorCodes = @(Get-CodeSet $Records "ERROR")
    $warningCodes = @(Get-CodeSet $Records "WARNING")
    $infoCodes = @(Get-CodeSet $Records "INFO")
    if (-not (Compare-StringSets $errorCodes @($Expected.error_codes))) { throw "ERROR diagnostic code set mismatch." }
    if (-not (Compare-StringSets $warningCodes @($Expected.warning_codes))) { throw "WARNING diagnostic code set mismatch." }
    if (-not (Compare-StringSets $infoCodes @($Expected.info_codes))) { throw "INFO diagnostic code set mismatch." }
    $factCount = @($Records | Where-Object { [string]::Equals([string](Get-RecordValue $_ "RecordType"), "FACT", [System.StringComparison]::OrdinalIgnoreCase) }).Count
    $aggregateCount = @($Records | Where-Object { [string]::Equals([string](Get-RecordValue $_ "RecordType"), "AGGREGATE", [System.StringComparison]::OrdinalIgnoreCase) }).Count
    if ($factCount -ne [int]$Expected.expected_fact_rows -or $aggregateCount -ne [int]$Expected.expected_aggregate_rows) { throw "FACT/AGGREGATE count mismatch." }
    if ($status -eq "INVALID" -and ($factCount -ne 0 -or $aggregateCount -ne 0)) { throw "INVALID snapshot contains FACT or AGGREGATE rows." }
    $statusRecord = $statusRows[0]
    foreach ($field in @("FileCount", "RowCount", "WeekCount", "DiagnosticCount", "ErrorCount", "WarningCount")) { [void](Assert-NonNegativeInteger (Get-RecordValue $statusRecord $field) "STATUS.$field") }
    # RowCount describes evaluated source rows.  VALID/WARNING publish those
    # rows as FACT records; INVALID is fail-closed and may publish zero FACT
    # records while retaining a non-zero evaluated-row count.
    if ($status -ne "INVALID" -and ([int64](Get-RecordValue $statusRecord "RowCount")) -ne $factCount) { throw "STATUS.RowCount does not match published FACT rows for a non-INVALID snapshot." }
    $diagnosticCount = @($Records | Where-Object { [string]::Equals([string](Get-RecordValue $_ "RecordType"), "DIAGNOSTIC", [System.StringComparison]::OrdinalIgnoreCase) }).Count
    if (([int64](Get-RecordValue $statusRecord "DiagnosticCount")) -ne $diagnosticCount) { throw "STATUS.DiagnosticCount does not match DIAGNOSTIC rows." }
    $errorCount = @($Records | Where-Object { [string]::Equals([string](Get-RecordValue $_ "RecordType"), "DIAGNOSTIC", [System.StringComparison]::OrdinalIgnoreCase) -and [string]::Equals([string](Get-RecordValue $_ "Severity"), "ERROR", [System.StringComparison]::OrdinalIgnoreCase) }).Count
    $warningCount = @($Records | Where-Object { [string]::Equals([string](Get-RecordValue $_ "RecordType"), "DIAGNOSTIC", [System.StringComparison]::OrdinalIgnoreCase) -and [string]::Equals([string](Get-RecordValue $_ "Severity"), "WARNING", [System.StringComparison]::OrdinalIgnoreCase) }).Count
    if (([int64](Get-RecordValue $statusRecord "ErrorCount")) -ne $errorCount -or ([int64](Get-RecordValue $statusRecord "WarningCount")) -ne $warningCount) { throw "STATUS diagnostic counters do not match DIAGNOSTIC rows." }
    foreach ($fact in $Records | Where-Object { [string]::Equals([string](Get-RecordValue $_ "RecordType"), "FACT", [System.StringComparison]::OrdinalIgnoreCase) }) {
        [void](Assert-NonNegativeInteger (Get-RecordValue $fact "SourceRow") "FACT.SourceRow")
    }
    if ($status -ne "INVALID") { Assert-KpiOracle $Records $KpiExpected $Date1904 }
    return [ordered]@{
        Status = "PASS"; ActualStatus = $status; FactRows = $factCount; AggregateRows = $aggregateCount
        SnapshotId = $identity.SnapshotId; EvaluationTimestampUtc = $identity.EvaluationTimestampUtc
        ErrorCodes = $errorCodes; WarningCodes = $warningCodes; InfoCodes = $infoCodes
    }
}

Export-ModuleMember -Function Convert-ComVector,Get-RecordValue,ConvertFrom-JsonPreservingDates,Normalize-ExcelDate,Get-CodeSet,Compare-StringSets,Assert-NullableNumber,Assert-NonNegativeInteger,Assert-KpiOracle,Get-SnapshotIdentity,Assert-Snapshot

Set-StrictMode -Version Latest

function Convert-ComVector {
    param([object]$Value)
    if ($null -eq $Value) { return @() }
    if (-not $Value.GetType().IsArray) { return @($Value) }
    $array = $Value
    if ($array.Rank -eq 1) {
        $items = for ($index = 0; $index -lt $array.GetLength(0); $index++) { $array.GetValue($index) }
    }
    elseif ($array.Rank -eq 2) {
        $items = for ($column = 0; $column -lt $array.GetLength(1); $column++) { $array.GetValue(0, $column) }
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
    if ([math]::Abs(([double]$Actual) - [double]$Expected) -gt $Tolerance) { throw "$Label numeric mismatch." }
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
            if ([int64](Get-RecordValue $actual $field) -ne [int64]$expected.$field) { throw "FACT $key $field mismatch." }
        }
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
                if ([int64](Get-RecordValue $row[0] $field[0]) -ne [int64]$expected.$($field[1])) { throw "KPI $week/$scope $($field[0]) mismatch." }
            }
            Assert-NullableNumber (Get-RecordValue $row[0] "Attainment") $expected.attainment "$week/$scope attainment"
            Assert-NullableNumber (Get-RecordValue $row[0] "ScrapRate") $expected.scrap_rate "$week/$scope scrap rate"
        }
    }
}

function Get-SnapshotIdentity {
    param([object[]]$Records)
    $ids = @($Records | ForEach-Object { [string](Get-RecordValue $_ "SnapshotId") } | Where-Object { $_ } | Sort-Object -Unique)
    $timestamps = @($Records | ForEach-Object { [string](Get-RecordValue $_ "EvaluationTimestampUtc") } | Where-Object { $_ } | Sort-Object -Unique)
    if ($ids.Count -ne 1 -or $timestamps.Count -ne 1) { throw "Snapshot identity is not stable across loaded records." }
    return [pscustomobject]@{ SnapshotId = $ids[0]; EvaluationTimestampUtc = $timestamps[0] }
}

function Assert-Snapshot {
    param(
        [object[]]$Records,
        [object]$Expected,
        [object]$KpiExpected,
        [object]$PreviousIdentity,
        [bool]$Date1904 = $false
    )
    $statusRows = @($Records | Where-Object { [string]::Equals([string](Get-RecordValue $_ "RecordType"), "STATUS", [System.StringComparison]::OrdinalIgnoreCase) })
    if ($statusRows.Count -ne 1) { throw "Expected exactly one STATUS row; found $($statusRows.Count)." }
    $status = [string](Get-RecordValue $statusRows[0] "Status")
    if ($status -ne [string]$Expected.status) { throw "Status mismatch: $status versus $($Expected.status)." }
    $identity = Get-SnapshotIdentity $Records
    if ($null -ne $PreviousIdentity -and $identity.SnapshotId -eq $PreviousIdentity.SnapshotId -and $identity.EvaluationTimestampUtc -eq $PreviousIdentity.EvaluationTimestampUtc) {
        throw "Refresh returned the previous snapshot identity."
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
    if ($status -ne "INVALID") { Assert-KpiOracle $Records $KpiExpected $Date1904 }
    return [ordered]@{
        Status = "PASS"; ActualStatus = $status; FactRows = $factCount; AggregateRows = $aggregateCount
        SnapshotId = $identity.SnapshotId; EvaluationTimestampUtc = $identity.EvaluationTimestampUtc
        ErrorCodes = $errorCodes; WarningCodes = $warningCodes; InfoCodes = $infoCodes
    }
}

Export-ModuleMember -Function Convert-ComVector,Get-RecordValue,Normalize-ExcelDate,Get-CodeSet,Compare-StringSets,Assert-NullableNumber,Assert-KpiOracle,Get-SnapshotIdentity,Assert-Snapshot

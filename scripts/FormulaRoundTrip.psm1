Set-StrictMode -Version Latest

function Normalize-MFormulaText {
    param([AllowNull()][string]$Formula)
    if ($null -eq $Formula) { return $null }

    # Excel COM may round-trip CRLF as LF and omit terminal newline bytes.
    # These are the only transformations permitted for comparison.
    $normalized = $Formula.Replace("`r`n", "`n")
    while ($normalized.EndsWith("`n", [System.StringComparison]::Ordinal)) {
        $normalized = $normalized.Substring(0, $normalized.Length - 1)
    }
    return $normalized
}

function Compare-MFormulaText {
    param(
        [AllowNull()][string]$Expected,
        [AllowNull()][string]$Actual
    )

    $exactMatch = [string]::Equals($Expected, $Actual, [System.StringComparison]::Ordinal)
    $normalizedExpected = Normalize-MFormulaText $Expected
    $normalizedActual = Normalize-MFormulaText $Actual
    $normalizedMatch = [string]::Equals($normalizedExpected, $normalizedActual, [System.StringComparison]::Ordinal)
    $status = if ($exactMatch) { "EXACT_MATCH" } elseif ($normalizedMatch) { "NORMALIZED_MATCH" } else { "FORMULA_MISMATCH" }

    return [pscustomobject][ordered]@{
        Status = $status
        Match = $normalizedMatch
        ExactMatch = $exactMatch
        NormalizedMatch = $normalizedMatch
        ExpectedLength = if ($null -eq $Expected) { 0 } else { $Expected.Length }
        ActualLength = if ($null -eq $Actual) { 0 } else { $Actual.Length }
    }
}

Export-ModuleMember -Function Normalize-MFormulaText,Compare-MFormulaText

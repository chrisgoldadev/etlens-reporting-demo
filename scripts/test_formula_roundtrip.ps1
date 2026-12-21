[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$OutputPath
)

$ErrorActionPreference = "Stop"
Import-Module (Join-Path $PSScriptRoot "FormulaRoundTrip.psm1") -Force

$cases = @(
    @{ Name = "identical-formula"; Expected = "let`n    A = 1`nin    A"; Actual = "let`n    A = 1`nin    A"; Status = "EXACT_MATCH" },
    @{ Name = "crlf-vs-lf"; Expected = "let`r`n    A = 1`r`nin    A"; Actual = "let`n    A = 1`nin    A"; Status = "NORMALIZED_MATCH" },
    @{ Name = "missing-terminal-crlf"; Expected = "let`r`n    A = 1`r`nin    A`r`n"; Actual = "let`r`n    A = 1`r`nin    A"; Status = "NORMALIZED_MATCH" },
    @{ Name = "missing-terminal-lf"; Expected = "let`n    A = 1`nin    A`n"; Actual = "let`n    A = 1`nin    A"; Status = "NORMALIZED_MATCH" },
    @{ Name = "code-change"; Expected = "let`n    A = 1`nin    A"; Actual = "let`n    A = 2`nin    A"; Status = "FORMULA_MISMATCH" },
    @{ Name = "case-change"; Expected = "let`n    A = 1`nin    A"; Actual = "let`n    a = 1`nin    A"; Status = "FORMULA_MISMATCH" },
    @{ Name = "text-value-change"; Expected = "let`n    A = `"one`"`nin    A"; Actual = "let`n    A = `"two`"`nin    A"; Status = "FORMULA_MISMATCH" },
    @{ Name = "numeric-value-change"; Expected = "let`n    A = 1`nin    A"; Actual = "let`n    A = 10`nin    A"; Status = "FORMULA_MISMATCH" },
    @{ Name = "internal-space-change"; Expected = "let`n    A = 1`nin    A"; Actual = "let`n    A  = 1`nin    A"; Status = "FORMULA_MISMATCH" }
)

$results = foreach ($case in $cases) {
    $comparison = Compare-MFormulaText $case.Expected $case.Actual
    [pscustomobject][ordered]@{
        Case = $case.Name
        ExpectedStatus = $case.Status
        ActualStatus = $comparison.Status
        Status = if ($comparison.Status -eq $case.Status) { "PASS" } else { "FAIL" }
        ExactMatch = $comparison.ExactMatch
        NormalizedMatch = $comparison.NormalizedMatch
    }
}

$parent = Split-Path -Parent $OutputPath
if (-not (Test-Path -LiteralPath $parent -PathType Container)) { New-Item -ItemType Directory -Path $parent | Out-Null }
$results | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $OutputPath -Encoding UTF8
if (@($results | Where-Object Status -ne "PASS").Count -gt 0) { exit 2 }
Write-Output ("Formula round-trip regression tests PASS: " + $OutputPath)
exit 0

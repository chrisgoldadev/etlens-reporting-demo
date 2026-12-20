[CmdletBinding()]
param(
    [string]$RepositoryRoot = (Join-Path $PSScriptRoot ".."),
    [Parameter(Mandatory = $true)][string]$OutputDirectory
)

# Minimal D3c first gate. It does not instantiate Excel COM, change the
# repository, or alter machine/global settings.
$ErrorActionPreference = "Stop"
$repo = [System.IO.Path]::GetFullPath($RepositoryRoot)
$output = [System.IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $output) { throw "OutputDirectory already exists; choose a new evidence directory." }
$repoPrefix = ($repo.TrimEnd('\', '/') + [System.IO.Path]::DirectorySeparatorChar)
if (($output + [System.IO.Path]::DirectorySeparatorChar).StartsWith($repoPrefix, [System.StringComparison]::OrdinalIgnoreCase)) { throw "OutputDirectory must be outside the repository." }
$parent = Split-Path -Parent $output
if (-not (Test-Path -LiteralPath $parent -PathType Container)) { New-Item -ItemType Directory -Path $parent | Out-Null }
New-Item -ItemType Directory -Path $output | Out-Null
$windowsPlatform = [Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT
$mHashes = [ordered]@{}
foreach ($source in Get-ChildItem -LiteralPath (Join-Path $repo "power-query") -Filter "*.m" -File | Sort-Object Name) { $mHashes[$source.Name] = (Get-FileHash -LiteralPath $source.FullName -Algorithm SHA256).Hash }
$result = [ordered]@{
    Gate = "D3c-Windows-preflight"
    NativeStatus = if ($windowsPlatform) { "PASS" } else { "NOT RUN" }
    PowerShellVersion = $PSVersionTable.PSVersion.ToString()
    WindowsPlatform = $windowsPlatform
    RepositorySha = (git -C $repo rev-parse HEAD 2>$null)
    MSourceSHA256 = $mHashes
    ExcelCOM = "NOT CHECKED BY DESIGN"
    Reason = if ($windowsPlatform) { "Windows path/runtime preflight passed; Excel COM is deliberately not instantiated by this gate." } else { "This gate requires Windows; no machine/runtime changes were made." }
}
$result | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath (Join-Path $output "d3c-windows-preflight.json") -Encoding UTF8
if (-not $windowsPlatform) { exit 3 }
exit 0

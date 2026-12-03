param(
    [string]$DataPath, [string]$RulePath, [string]$SrcGoalsPath,
    [string]$PptPath, [string]$OutputPptPath, [string]$PublicOutputDir,
    [switch]$SkipPublicOutputSync, [double]$MaxAgeHours, [int]$MinRows,
    [double]$LeftInch, [double]$TopInch
)

$ErrorActionPreference = "Stop"
$options = @{
    DataPath = "--data"; RulePath = "--rules"; SrcGoalsPath = "--src-goals"
    PptPath = "--ppt-template"; OutputPptPath = "--output-ppt"; PublicOutputDir = "--public-dir"
    MaxAgeHours = "--max-age-hours"; MinRows = "--min-rows"
    LeftInch = "--left-inch"; TopInch = "--top-inch"
}
$cliArgs = @("--weekly")
foreach ($key in $options.Keys) {
    if ($PSBoundParameters.ContainsKey($key)) {
        $value = [Convert]::ToString($PSBoundParameters[$key], [cultureinfo]::InvariantCulture)
        $cliArgs += "$($options[$key])=$value"
    }
}
if ($SkipPublicOutputSync) { $cliArgs += "--skip-sync" }

$project = Split-Path -Parent $PSScriptRoot
Push-Location -LiteralPath $project
try {
    & uv run python main.py @cliArgs
    exit $LASTEXITCODE
} finally {
    Pop-Location
}

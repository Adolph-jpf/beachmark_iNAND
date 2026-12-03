[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidatePattern('^\d{4}FW(0?[1-9]|[1-4]\d|5[0-3])$')][string]$ReportWeek,
    [Parameter(Mandatory)][string]$ExcelPath,
    [Parameter(Mandatory)][string]$PptPath,
    [Parameter(Mandatory)][string]$PublicOutputDir
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)

$baseName = "WW{0:D2}_{1}_bechmark" -f ([int]$ReportWeek.Substring(6)), $ReportWeek.Substring(0, 4)
$publicPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($PublicOutputDir)
$dir = [IO.Directory]::CreateDirectory($publicPath).FullName
$runId = [guid]::NewGuid().ToString("N")
$reports = foreach ($pair in @(
    @{ Source = $ExcelPath; Extension = ".xlsx" }
    @{ Source = $PptPath; Extension = ".pptx" }
)) {
    $target = Join-Path $dir ($baseName + $pair.Extension)
    [pscustomobject]@{
        Source = (Get-Item -LiteralPath $pair.Source -ErrorAction Stop).FullName
        Target = $target
        Staged = "$target.$runId.tmp"
        Backup = "$target.$runId.bak"
        Published = $false
    }
}

# Serialize same-week publications across clients on the share.
$lock = [IO.FileStream]::new((Join-Path $dir ".$baseName.lock"), [IO.FileMode]::OpenOrCreate,
    [IO.FileAccess]::ReadWrite, [IO.FileShare]::None, 4096, [IO.FileOptions]::DeleteOnClose)
try {
    foreach ($report in $reports) {
        [IO.File]::Copy($report.Source, $report.Staged)
    }
    try {
        foreach ($report in $reports) {
            if ([IO.File]::Exists($report.Target)) {
                [IO.File]::Replace($report.Staged, $report.Target, $report.Backup)
            } else {
                [IO.File]::Move($report.Staged, $report.Target)
            }
            $report.Published = $true
        }
    } catch {
        # If the second file is locked, restore the first to its previous version.
        foreach ($report in $reports) {
            if ($report.Published) {
                if ([IO.File]::Exists($report.Backup)) {
                    [IO.File]::Replace($report.Backup, $report.Target, $report.Staged)
                } else {
                    [IO.File]::Delete($report.Target)
                }
            }
        }
        throw
    }
    foreach ($report in $reports) {
        [IO.File]::Delete($report.Backup)
        Write-Output ("Shared report: {0}" -f $report.Target)
    }
} finally {
    try {
        foreach ($report in $reports) { [IO.File]::Delete($report.Staged) }
    } finally {
        $lock.Dispose()
    }
}

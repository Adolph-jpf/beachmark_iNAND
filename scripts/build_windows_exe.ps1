param(
    [string]$Name = "INANDBenchmark"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Write-Host "== Build Windows GUI executable =="
uv run pyinstaller `
    --noconfirm `
    --clean `
    --onefile `
    --windowed `
    --name $Name `
    --paths src `
    --add-data "scripts/paste_excel_to_ppt.ps1;scripts" `
    --add-data "scripts/sync_weekly_report.ps1;scripts" `
    main.py

if ($LASTEXITCODE -ne 0) { throw "PyInstaller failed ($LASTEXITCODE)" }

$exe = Join-Path "dist" ($Name + ".exe")
if (-not (Test-Path $exe)) {
    throw "Build failed: $exe not found"
}

Write-Host "Built: $((Resolve-Path $exe).Path)"

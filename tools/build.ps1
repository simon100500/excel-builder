param(
    [Parameter(Mandatory = $true)]
    [string]$SourcePath,

    [Parameter(Mandatory = $false)]
    [string]$Version,

    [Parameter(Mandatory = $false)]
    [switch]$SkipExport,

    [Parameter(Mandatory = $false)]
    [switch]$SkipImport
)

$ErrorActionPreference = "Stop"

$SourcePath = (Resolve-Path -LiteralPath $SourcePath).Path
$srcDir = [System.IO.Path]::GetFileNameWithoutExtension($SourcePath) + "_src"
$srcPath = Join-Path (Split-Path -Parent $SourcePath) $srcDir

if (-not $Version) {
    $Version = (Get-Date -Format "yyyy.MM.dd")
}

$timestamp = Get-Date -Format "yyyy-MM-dd_HHmm"
$output = Join-Path (Split-Path -Parent $SourcePath) ("build_${Version}_${timestamp}.xlsm")

Write-Host "=== Build: $SourcePath -> $output ===" -ForegroundColor Cyan

# 1. Export sources from original
if (-not $SkipExport) {
    Write-Host "[1/3] Exporting sources..." -ForegroundColor Yellow
    & "$PSScriptRoot\export_excel_sources.ps1" -WorkbookPath $SourcePath -OutputRoot $srcPath
    if (-not $?) { throw "Export failed" }
} else {
    Write-Host "[1/3] Skipped export (--SkipExport)" -ForegroundColor Gray
}

# 2. Copy source file to versioned output
Write-Host "[2/3] Copying -> $output ..." -ForegroundColor Yellow
Copy-Item -LiteralPath $SourcePath -Destination $output -Force

# 3. Import sources into versioned file
if (-not $SkipImport) {
    Write-Host "[3/3] Importing sources..." -ForegroundColor Yellow
    $vbaFiles = @(Get-ChildItem -LiteralPath "$srcPath\vba" -Include *.bas, *.cls, *.frm -Recurse | ForEach-Object { $_.FullName })
    $pqFiles = @(Get-ChildItem -LiteralPath "$srcPath\power-query" -Filter *.pq | ForEach-Object { $_.FullName })

    if ($vbaFiles.Count -eq 0 -and $pqFiles.Count -eq 0) {
        Write-Host "  No sources to import (run export first)" -ForegroundColor Red
    } else {
        Write-Host "  VBA files: $($vbaFiles.Count), PQ files: $($pqFiles.Count)" -ForegroundColor Gray
        & "$PSScriptRoot\import_excel_sources.ps1" -WorkbookPath $output -VbaFiles $vbaFiles -QueryFiles $pqFiles
        if (-not $?) { throw "Import failed" }
    }
} else {
    Write-Host "[3/3] Skipped import (--SkipImport)" -ForegroundColor Gray
}

# Check for hidden processes
Write-Host "[check] Checking hidden Excel processes..." -ForegroundColor Yellow
& "$PSScriptRoot\check_excel_processes.ps1"

Write-Host "=== Done: $output ===" -ForegroundColor Green

param(
    [Parameter(Mandatory = $true, Position = 0)]
    [ValidateSet("export", "build", "import", "check")]
    [string]$Command,

    [Parameter(Mandatory = $false)]
    [string]$WorkbookPath,

    [Parameter(Mandatory = $false)]
    [string]$SourcePath,

    [Parameter(Mandatory = $false)]
    [string]$OutputRoot,

    [Parameter(Mandatory = $false)]
    [string]$Version,

    [Parameter(Mandatory = $false)]
    [string[]]$VbaFiles = @(),

    [Parameter(Mandatory = $false)]
    [string[]]$QueryFiles = @(),

    [Parameter(Mandatory = $false)]
    [switch]$SkipExport,

    [Parameter(Mandatory = $false)]
    [switch]$SkipImport
)

$ErrorActionPreference = "Stop"

$skillRoot = Split-Path -Parent $PSScriptRoot
$toolsRoot = Join-Path $skillRoot "tools"

function Require-Value {
    param(
        [string]$Name,
        [string]$Value
    )

    if ([string]::IsNullOrWhiteSpace($Value)) {
        throw "$Name is required for '$Command'."
    }
}

switch ($Command) {
    "export" {
        Require-Value -Name "WorkbookPath" -Value $WorkbookPath

        $argsList = @("-WorkbookPath", $WorkbookPath)
        if ($OutputRoot) {
            $argsList += @("-OutputRoot", $OutputRoot)
        }

        & (Join-Path $toolsRoot "export_excel_sources.ps1") @argsList
        break
    }

    "build" {
        $path = if ($SourcePath) { $SourcePath } else { $WorkbookPath }
        Require-Value -Name "SourcePath" -Value $path

        $argsList = @("-SourcePath", $path)
        if ($Version) {
            $argsList += @("-Version", $Version)
        }
        if ($SkipExport) {
            $argsList += "-SkipExport"
        }
        if ($SkipImport) {
            $argsList += "-SkipImport"
        }

        & (Join-Path $toolsRoot "build.ps1") @argsList
        break
    }

    "import" {
        Require-Value -Name "WorkbookPath" -Value $WorkbookPath

        if ($VbaFiles.Count -eq 0 -and $QueryFiles.Count -eq 0) {
            throw "At least one -VbaFiles or -QueryFiles path is required for 'import'."
        }

        $argsList = @("-WorkbookPath", $WorkbookPath)
        if ($VbaFiles.Count -gt 0) {
            $argsList += "-VbaFiles"
            $argsList += $VbaFiles
        }
        if ($QueryFiles.Count -gt 0) {
            $argsList += "-QueryFiles"
            $argsList += $QueryFiles
        }

        & (Join-Path $toolsRoot "import_excel_sources.ps1") @argsList
        break
    }

    "check" {
        & (Join-Path $toolsRoot "check_excel_processes.ps1")
        break
    }
}

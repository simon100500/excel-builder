param(
    [Parameter(Mandatory = $true)]
    [string]$WorkbookPath,

    [Parameter(Mandatory = $false)]
    [string[]]$VbaFiles = @(),

    [Parameter(Mandatory = $false)]
    [string[]]$QueryFiles = @()
)

$ErrorActionPreference = "Stop"

$WorkbookPath = (Resolve-Path -LiteralPath $WorkbookPath).Path
$resolvedVbaFiles = @($VbaFiles | Where-Object { $_ } | ForEach-Object { (Resolve-Path -LiteralPath $_).Path })
$resolvedQueryFiles = @($QueryFiles | Where-Object { $_ } | ForEach-Object { (Resolve-Path -LiteralPath $_).Path })

$excel = $null
$wb = $null

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false

    $wb = $excel.Workbooks.Open($WorkbookPath, 0, $false)

    $updatedVba = @()
    foreach ($file in $resolvedVbaFiles) {
        $componentName = [System.IO.Path]::GetFileNameWithoutExtension($file)
        $component = $wb.VBProject.VBComponents.Item($componentName)
        if (-not $component) {
            throw "VBA component not found: $componentName"
        }

        $codeModule = $component.CodeModule
        $newCode = Get-Content -Raw -LiteralPath $file -Encoding UTF8

        if ($codeModule.CountOfLines -gt 0) {
            $codeModule.DeleteLines(1, $codeModule.CountOfLines)
        }
        if ($newCode) {
            $codeModule.AddFromString($newCode)
        }

        $updatedVba += $componentName
    }

    $updatedQueries = @()
    foreach ($file in $resolvedQueryFiles) {
        $queryName = [System.IO.Path]::GetFileNameWithoutExtension($file)
        $formula = Get-Content -Raw -LiteralPath $file -Encoding UTF8
        $query = $null
        try { $query = $wb.Queries.Item($queryName) } catch { }
        if ($query) {
            $query.Formula = $formula
        } else {
            $wb.Queries.Add($queryName, $formula) | Out-Null
        }
        $updatedQueries += $queryName
    }

    $wb.Save()

    [pscustomobject]@{
        Workbook = $WorkbookPath
        UpdatedVba = $updatedVba
        UpdatedQueries = $updatedQueries
    } | ConvertTo-Json -Depth 3
}
finally {
    if ($wb) {
        $wb.Close($false) | Out-Null
    }
    if ($excel) {
        $excel.Quit() | Out-Null
    }
    if ($wb) {
        [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($wb)
    }
    if ($excel) {
        [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
    Remove-Variable wb, excel -ErrorAction SilentlyContinue
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

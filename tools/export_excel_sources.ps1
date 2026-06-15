param(
    [Parameter(Mandatory = $true)]
    [string]$WorkbookPath,

    [Parameter(Mandatory = $false)]
    [string]$OutputRoot
)

$ErrorActionPreference = "Stop"

$WorkbookPath = (Resolve-Path -LiteralPath $WorkbookPath).Path
if (-not $OutputRoot) {
    $base = [System.IO.Path]::GetFileNameWithoutExtension($WorkbookPath)
    $OutputRoot = Join-Path (Split-Path -Parent $WorkbookPath) ($base + "_src")
}

$vbaDir = Join-Path $OutputRoot "vba"
$pqDir = Join-Path $OutputRoot "power-query"
$metaDir = Join-Path $OutputRoot "meta"
New-Item -ItemType Directory -Force -Path $vbaDir, $pqDir, $metaDir | Out-Null

$excel = $null
$wb = $null

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false

    $wb = $excel.Workbooks.Open($WorkbookPath, 0, $true)

    $components = @()
    foreach ($comp in $wb.VBProject.VBComponents) {
        $ext = switch ($comp.Type) {
            1 { ".bas" }
            2 { ".cls" }
            3 { ".frm" }
            100 { ".cls" }
            default { ".txt" }
        }

        $safeName = $comp.Name -replace '[\\/:*?"<>|]', '_'
        $filePath = Join-Path $vbaDir ($safeName + $ext)
        $codeModule = $comp.CodeModule
        $text = if ($codeModule.CountOfLines -gt 0) {
            $codeModule.Lines(1, $codeModule.CountOfLines)
        } else {
            ""
        }

        Set-Content -LiteralPath $filePath -Value $text -Encoding UTF8
        $components += [pscustomobject]@{
            Name = $comp.Name
            Type = $comp.Type
            Lines = $codeModule.CountOfLines
            File = Split-Path $filePath -Leaf
        }
    }

    $queries = @()
    foreach ($query in $wb.Queries) {
        $safeName = $query.Name -replace '[\\/:*?"<>|]', '_'
        $filePath = Join-Path $pqDir ($safeName + ".pq")
        Set-Content -LiteralPath $filePath -Value $query.Formula -Encoding UTF8
        $queries += [pscustomobject]@{
            Name = $query.Name
            FormulaLength = $query.Formula.Length
            File = Split-Path $filePath -Leaf
        }
    }

    $tables = @()
    foreach ($ws in $wb.Worksheets) {
        foreach ($lo in $ws.ListObjects) {
            $headers = @()
            foreach ($cell in $lo.HeaderRowRange.Cells) {
                $headers += [string]$cell.Text
            }

            $tables += [pscustomobject]@{
                Sheet = $ws.Name
                Table = $lo.Name
                Range = $lo.Range.Address($false, $false)
                Rows = $lo.ListRows.Count
                Cols = $lo.ListColumns.Count
                Headers = $headers -join " | "
            }
        }
    }

    $components | Sort-Object Lines -Descending | ConvertTo-Csv -NoTypeInformation |
        Set-Content -LiteralPath (Join-Path $metaDir "vba-components.csv") -Encoding UTF8
    $queries | Sort-Object FormulaLength -Descending | ConvertTo-Csv -NoTypeInformation |
        Set-Content -LiteralPath (Join-Path $metaDir "power-query.csv") -Encoding UTF8
    $tables | Sort-Object Sheet, Table | ConvertTo-Csv -NoTypeInformation |
        Set-Content -LiteralPath (Join-Path $metaDir "tables.csv") -Encoding UTF8

    [pscustomobject]@{
        Workbook = $WorkbookPath
        OutputRoot = $OutputRoot
        VbaFiles = $components.Count
        QueryFiles = $queries.Count
        Tables = $tables.Count
    } | ConvertTo-Json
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

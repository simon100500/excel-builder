$excelProcesses = Get-CimInstance Win32_Process -Filter "name='EXCEL.EXE'" -ErrorAction SilentlyContinue |
    ForEach-Object {
        $process = Get-Process -Id $_.ProcessId -ErrorAction SilentlyContinue
        [pscustomobject]@{
            Id = $_.ProcessId
            MainWindowTitle = if ($process) { $process.MainWindowTitle } else { "" }
            CreationDate = $_.CreationDate
            CommandLine = $_.CommandLine
        }
    }

if (-not $excelProcesses) {
    "No EXCEL processes found."
    exit 0
}

$excelProcesses | Format-Table -AutoSize -Wrap

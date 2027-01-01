$ErrorActionPreference = 'Stop'
$dir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
[void][IO.Directory]::CreateDirectory($dir)
$inputFile = Join-Path $dir 'input.xlsx'
$savedFile = Join-Path $dir 'saved.xlsx'
$excel = $null
$book = $null
try {
    [IO.File]::WriteAllBytes($inputFile,[Convert]::FromBase64String($payload))
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3
    $excel.EnableEvents = $false
    Write-Output "Excel $($excel.Version) build $($excel.Build)"
    foreach ($file in $inputFile,$savedFile) {
        $book = $excel.Workbooks.Open($file,0,$false)
        # Allow Excel to finish initializing the window before COM calls.
        Start-Sleep -Milliseconds 750
        $excel.CalculateFull()
        Write-Output "Opened $([IO.Path]::GetFileName($file))"
        if ($book.RepairMode -or $book.Worksheets.Count -ne 7) { throw 'Wrong sheet count or repaired workbook' }
        for ($i=1;$i -le 5;$i++) {
            $chart = $book.Worksheets.Item($i+1).ChartObjects(1).Chart
            $keep = !$edited -or $i -ne 4
            $series = $chart.SeriesCollection(1)
            $amount = $series.Trendlines().Count
            if ($amount -ne [int]$keep) { throw "Unexpected trendline count $amount in chart $i" }
            if ($keep) {
                $fit = $series.Trendlines(1)
                if ($fit.Type -ne -4132 -or !$fit.DisplayRSquared -or [bool]$fit.DisplayEquation -eq [bool]$edited) {
                    throw "Unexpected trendline in chart $i type $($fit.Type) R2 $($fit.DisplayRSquared) equation $($fit.DisplayEquation)"
                }
                [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($fit)
            }
            if (($series.Values -join ',') -ne '8,14,9,18') { throw "Source values changed in chart $i" }
            if ($i -ne 3) {
                if ([bool]$chart.HasDataTable -ne $keep) { throw "Unexpected data table state in chart $i" }
                if ($keep -and [bool]$chart.DataTable.ShowLegendKey -ne (($i -eq 2) -eq [bool]$edited)) {
                    throw "Unexpected legend key state in chart $i"
                }
            }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($series)
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($chart)
        }
        Write-Output "Verified five linear trends, equations, R squared, chart data tables and legend keys (edited=$edited)"
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,51) }
        $book.Close($false)
        $book = $null
    }
    Write-Output "OUTPUT $([Convert]::ToBase64String([IO.File]::ReadAllBytes($savedFile)))"
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [IO.Directory]::Delete($dir,$true)
}

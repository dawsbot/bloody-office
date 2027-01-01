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
        if ($book.RepairMode -or $book.Worksheets.Count -ne 4) { throw 'Chart workbook integrity failure' }
        for ($i=1; $i -le 3; $i++) {
            $chart=$book.Worksheets.Item($i+1).ChartObjects(1).Chart
            if ($i -eq 1) {
                $expected = if ($edited) { 52 } else { 57 }
                if ($chart.ChartType -ne $expected) { throw "Chart type $($chart.ChartType), expected $expected" }
            }
            $values = $chart.SeriesCollection(1).Values
            $want = if ($edited -and $i -eq 3) { '12,18' } else { '12,18,9' }
            if ($edited -and $i -eq 3) {
                if ($chart.SeriesCollection(1).Formula -notmatch 'Sales' -or ($chart.SeriesCollection(1).XValues -join ',') -ne 'East,West') { throw 'Incorrect updated source' }
            }
            if (($values -join ',') -ne $want) { throw "Series values changed for chart $i" }
            if ($edited -and $i -eq 2) {
                if ($chart.HasLegend -or $chart.HasTitle) { throw 'Expected title and legend removal' }
            } else {
                $caption=if ($edited -and $i -eq 1) { 'North < East & West' } else { "Units & region $i" }
                $position=if ($i -ne 1) { -4152 } elseif ($edited) { -4131 } else { -4107 }
                if (!$chart.HasTitle -or $chart.ChartTitle.Text -ne $caption) { throw "Chart title $i" }
                if (!$chart.HasLegend -or $chart.Legend.Position -ne $position) { throw "Legend position $i" }
            }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($chart)
        }
        Write-Output "Verified titles, legends and series on three charts (edited=$edited)"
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

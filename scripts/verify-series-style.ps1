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
        $types = @(57,65,51,1,81,15)
        $rgb = if ($edited) { 0x713BD0 } else { 0xC07000 }
        for ($i=0;$i -lt 6;$i++) {
            $chart = $book.Worksheets.Item($i+2).ChartObjects(1).Chart
            $index = if ($i -eq 5) { 1 } else { 2 }
            $count = if ($i -eq 5) { 1 } else { 3 }
            if ($chart.ChartType -ne $types[$i] -or $chart.SeriesCollection().Count -ne $count) {
                throw "Unexpected chart $i type $($chart.ChartType), series count $($chart.SeriesCollection().Count)"
            }
            $series = $chart.SeriesCollection($index)
            $actual = if ($i -eq 1 -or $i -eq 4) { $series.Format.Line.ForeColor.RGB } else { $series.Format.Fill.ForeColor.RGB }
            if ($actual -ne $rgb) { throw "Wrong series color in chart $i, expected $rgb got $actual" }
            $values = if ($i -eq 5) { '8,14,9,18' } else { '15,12,17,20' }
            if (($series.Values -join ',') -ne $values) { throw "Values changed in chart $i" }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($series)
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($chart)
        }
        Write-Output "Verified six series colors, plot types and all styled values (edited=$edited)"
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

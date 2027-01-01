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
            $y = $chart.Axes(2)
            if ($edited) {
                if (!$y.MinimumScaleIsAuto -or [bool]$y.MaximumScaleIsAuto -ne ($i -eq 4)) { throw "Expected automatic bounds in chart $i" }
                if ($i -ne 4 -and $y.MaximumScale -ne 40) { throw "Unexpected maximum in chart $i" }
            } elseif ($y.MinimumScale -ne -2.5 -or $y.MaximumScale -ne 30 -or $y.MinimumScaleIsAuto -or $y.MaximumScaleIsAuto) {
                throw "Unexpected value bounds in chart $i ($($y.MinimumScale), $($y.MaximumScale))"
            }
            if ($i -eq 3) {
                $x = $chart.Axes(1)
                $lo = if ($edited) { -1 } else { 0.5 }
                $hi = if ($edited) { 6 } else { 4.5 }
                if ($x.MinimumScale -ne $lo -or $x.MaximumScale -ne $hi) { throw 'Unexpected scatter X bounds' }
                [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($x)
            }
            if (($chart.SeriesCollection(1).Values -join ',') -ne '8,14,9,18') { throw "Values changed in chart $i" }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($y)
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($chart)
        }
        Write-Output "Verified five chart value axes, scatter X bounds, manual and automatic scales (edited=$edited)"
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

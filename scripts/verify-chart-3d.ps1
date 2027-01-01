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
        if ($book.RepairMode -or $book.Worksheets.Count -ne 7) { throw "Wrong sheet count or repaired workbook" }
        $types = @(60,-4101,-4151,54,-4098,-4102)
        $sheet = $book.Worksheets.Item('Production')
        if ($sheet.Range('J1').Value2 -ne 36 -or !$sheet.Range('J1').HasFormula) { throw 'Source worksheet changed' }
        $names = @('B1','C1','D1')
        $values = @('8,14,9,18','15,12,17,20','4,9,16,12')
        $change = 'B2'
        $refreshed = '88,14,9,18'
        $x = '1,2,3,4'
        if ($edited) {
            $names = @('F2','F3','F4')
            $values = @('11,12,13','21,22,23','31,32,33')
            $change = 'G2'
            $refreshed = '88,12,13'
            $x = '100,200,300'
        }
        for ($i=0;$i -lt 6;$i++) {
            $chart = $book.Worksheets.Item($i+2).ChartObjects(1).Chart
            if (!$edited -and $file -eq $inputFile) {
                # Use Excel itself to generate the camera, depth axis, walls and 3D series.
                $chart.ChartType = $types[$i]
                if ($i -eq 3) { $chart.Rotation = 17 }
            }
            if ($i -eq 3 -and $chart.Rotation -ne 17) { throw "3D rotation changed to $($chart.Rotation)" }
            $count = if ($i -eq 5) { 1 } else { $names.Length }
            if ($chart.ChartType -ne $types[$i] -or $chart.SeriesCollection().Count -ne $count) {
                throw "Unexpected chart $i type $($chart.ChartType) count $($chart.SeriesCollection().Count)"
            }
            for ($j=0;$j -lt $count;$j++) {
                $line = $chart.SeriesCollection($j+1)
                $formula = $line.Formula.Replace('$','').Replace("'","")
                $name = 'Production!' + $names[$j] + ','
                if (!$formula.Contains($name) -or ($line.Values -join ',') -ne $values[$j] -or ($line.XValues -join ',') -ne $x) {
                    throw "Mismatch chart $i series $j $formula x=$($line.XValues) y=$($line.Values)"
                }
                [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($line)
            }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($chart)
        }
        $old = $sheet.Range($change).Value2
        $sheet.Range($change).Value2 = 88.0
        $excel.CalculateFull()
        for ($i=2;$i -le 7;$i++) {
            $line = $book.Worksheets.Item($i).ChartObjects(1).Chart.SeriesCollection(1)
            if (($line.Values -join ',') -ne $refreshed) { throw "Source refresh failed on $i" }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($line)
        }
        $sheet.Range($change).Value2 = $old
        $excel.CalculateFull()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet)
        Write-Output "Verified 3D and radar chart types, rotation, linked series names, X/Y values and live source updates (edited=$edited)"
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

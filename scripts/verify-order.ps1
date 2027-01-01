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
        $types = @(57,65,-4169,51,1,-4120)
        $titles = @("Paris","Lyon & Paris","New York")
        $values = @("8,14,9,18","15,12,17,20","4,9,16,12")
        if ($edited) {
            $titles = @("Lyon & Paris","Paris","New York")
            $values = @("15,12,17,20","8,14,9,18","4,9,16,12")
        }
        for ($i=0;$i -lt 5;$i++) {
            $chart = $book.Worksheets.Item($i+2).ChartObjects(1).Chart
            $count = if ($i -eq 5) { 1 } else { 3 }
            Write-Output "Chart $i type $($chart.ChartType) series $($chart.SeriesCollection().Count)"
            if ($chart.ChartType -ne $types[$i] -or $chart.SeriesCollection().Count -ne $count) { throw "Unexpected chart $i" }
            for ($j=0;$j -lt $count;$j++) {
                $line = $chart.SeriesCollection($j+1)
                if ($line.Name -ne $titles[$j] -or ($line.Values -join ',') -ne $values[$j]) { throw "Mismatch series $i $j $($line.Name) $($line.Values)" }
            }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($line)
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($chart)
        }
        $book.Worksheets.Item(1).Range('B2').Value2 = 21.0
        $excel.CalculateFull()
        for ($i=2;$i -le 6;$i++) {
            $line = $book.Worksheets.Item($i).ChartObjects(1).Chart.SeriesCollection(1+$edited)
            if (($line.Values -join ',') -ne '21,14,9,18') { throw "Source refresh failed on $i" }
        }
        $book.Worksheets.Item(1).Range('B2').Value2 = 8.0
        $excel.CalculateFull()
        Write-Output "Verified 15 chart series and five source changes (edited=$edited)"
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

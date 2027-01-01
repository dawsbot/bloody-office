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
        $pos = if ($edited) { @(3,1,1,3) } else { @(2,0,0,2) }
        for ($i=1;$i -le 6;$i++) {
            $chart = $book.Worksheets.Item($i+1).ChartObjects(1).Chart
            $count = if ($i -eq 6) { 1 } else { 3 }
            if ($chart.SeriesCollection().Count -ne $count) { throw "Unexpected series count in chart $i" }
            for ($j=1;$j -le $count;$j++) {
                $series = $chart.SeriesCollection($j)
                if (!$series.HasDataLabels) { throw "Missing labels on $i series $j" }
                $labels = $series.DataLabels()
                if ([bool]$labels.ShowValue -ne (!$edited -or $i -ne 6) -or [bool]$labels.ShowSeriesName -ne [bool]$edited) {
                    throw "Wrong value or series name flags for chart $i series $j"
                }
                if ($i -ne 3 -and [bool]$labels.ShowCategoryName -eq [bool]$edited) { throw "Wrong category flag on chart $i" }
                if ($i -eq 6 -and !$labels.ShowPercentage) { throw 'Missing doughnut percent labels' }
                if ($i -le 4 -and $labels.Position -ne $pos[$i-1]) { throw "Unexpected chart $i label position $($labels.Position)" }
                [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($labels)
                [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($series)
            }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($chart)
        }
        Write-Output "Verified positions, category, series name, value and percentage labels (edited=$edited)"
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

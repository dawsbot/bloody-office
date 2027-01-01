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
        $types = if ($edited) { @(4,-4133,3,6,5) } else { @(3,5,-4133,4,6) }
        $parameter = if ($edited) { 3 } else { 2 }
        for ($i=1;$i -le 5;$i++) {
            $chart = $book.Worksheets.Item($i+1).ChartObjects(1).Chart
            $series = $chart.SeriesCollection(1)
            if ($series.Trendlines().Count -ne 1) { throw "Missing fitted trend in chart $i" }
            $fit = $series.Trendlines(1)
            if ($fit.Type -ne $types[$i-1]) { throw "Unexpected chart $i trend type $($fit.Type)" }
            if ($fit.Type -eq 3 -and $fit.Order -ne $parameter) { throw "Wrong polynomial order $($fit.Order)" }
            if ($fit.Type -eq 6 -and $fit.Period -ne $parameter) { throw "Wrong moving average period $($fit.Period)" }
            if ($fit.Type -ne 6 -and !$fit.DisplayEquation) { throw "Missing equation in chart $i" }
            if (($series.Values -join ',') -ne '8,14,9,18') { throw "Values changed in chart $i" }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($fit)
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($series)
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($chart)
        }
        Write-Output "Verified exponential, logarithmic, power, polynomial and moving average trends (edited=$edited)"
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

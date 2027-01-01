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
        Write-Output "Opened $([IO.Path]::GetFileName($file))"
        if ($book.RepairMode) { throw 'Excel repaired the workbook' }
        $chart = $book.Worksheets.Item(1).ChartObjects(1).Chart
        if ($chart.SeriesCollection().Count -ne 3) { throw "Series count $($chart.SeriesCollection().Count)" }
        # xlColumnClustered 51, xlArea 1, xlLine 4 or xlLineMarkers 65;
        # AxisGroup 1 primary, 2 secondary.
        $kinds = @(@(51),@(1),@(4,65))
        $groups = @(1,1,2)
        for ($j=0;$j -lt 3;$j++) {
            $line = $chart.SeriesCollection($j+1)
            if ($kinds[$j] -notcontains $line.ChartType -or $line.AxisGroup -ne $groups[$j]) {
                throw "Series $j type $($line.ChartType) axis group $($line.AxisGroup)"
            }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($line)
        }
        if (!$chart.HasAxis(2,2)) { throw 'No secondary value axis' }
        $axis = $chart.Axes(2,2)
        Write-Output "Secondary value axis $($axis.MinimumScale) to $($axis.MaximumScale)"
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($axis)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($chart)
        Write-Output 'Verified combo series types and the secondary axis'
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

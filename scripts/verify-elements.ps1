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
        for ($i=2;$i -le 7;$i++) {
            $chart = $book.Worksheets.Item($i).ChartObjects(1).Chart
            if ($i -ne 7) {
                $x = $chart.Axes(1)
                $y = $chart.Axes(2)
                Write-Output "Chart $i titles $($x.HasTitle) $($y.HasTitle) grid $($y.HasMajorGridlines)"
                if (!$y.HasTitle -or $y.HasMajorGridlines -ne [bool]$edited) { throw "Unexpected value axis on $i" }
                if ($edited) {
                    if ($x.HasTitle -or $y.AxisTitle.Text -ne 'Total') { throw "Edited titles on $i" }
                } elseif (!$x.HasTitle -or $x.AxisTitle.Text -ne 'Report & week' -or $y.AxisTitle.Text -ne 'Units') { throw "Missing titles on $i" }
            }
            foreach ($s in $chart.SeriesCollection()) {
                if ($s.HasDataLabels -eq [bool]$edited) { throw "Unexpected labels on $i" }
                if (!$edited -and !$s.DataLabels().ShowValue) { throw "No value label on $i" }
            }
        }
        Write-Output "Verified six chart layouts with 16 series (edited=$edited)"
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

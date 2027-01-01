$ErrorActionPreference = 'Stop'
# Opens the workbook the "Excel stock and surface round trip" test writes:
# eight charts Sheets created (High-Low-Close, Open-High-Low-Close, the two
# volume variants, 3-D surface, wireframe, contour and wireframe contour)
# across the Prices, Hlc, Ohlc and Vhlc sheets. Excel must open it without
# repair, report the chart types and the expected series counts, then save
# a copy Sheets reimports. Results are unverified until this has run.
$dir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
[void][IO.Directory]::CreateDirectory($dir)
$inputFile = Join-Path $dir 'input.xlsx'
$savedFile = Join-Path $dir 'saved.xlsx'
$excel = $null
$book = $null
# xlStockHLC 88, xlStockOHLC 89, xlStockVHLC 90, xlStockVOHLC 91,
# xlSurface 83, xlSurfaceWireframe 84, xlSurfaceTopView 85, xlSurfaceTopViewWireframe 86
$expected = @{ 88 = 3; 89 = 4; 90 = 4; 91 = 5; 83 = 3; 84 = 3; 85 = 3; 86 = 3 }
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
        if ($book.RepairMode) { throw 'Excel repaired the stock and surface workbook' }
        $seen = @{}
        foreach ($sheet in $book.Worksheets) {
            for ($i = 1; $i -le $sheet.ChartObjects().Count; $i++) {
                $chart = $sheet.ChartObjects($i).Chart
                $type = [int]$chart.ChartType
                $count = $chart.SeriesCollection().Count
                Write-Output "$($sheet.Name) chart $i type $type series $count"
                if (!$expected.ContainsKey($type)) { throw "Unexpected chart type $type on $($sheet.Name)" }
                if ($count -ne $expected[$type]) { throw "Chart type $type has $count series" }
                $seen[$type] = $true
                [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($chart)
            }
        }
        foreach ($type in $expected.Keys) { if (!$seen[$type]) { throw "Missing chart type $type" } }
        Write-Output "Verified $([IO.Path]::GetFileName($file))"
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,51) }
        $book.Close($false)
        $book = $null
    }
    Write-Output "OUTPUT $([Convert]::ToBase64String([IO.File]::ReadAllBytes($savedFile)))"
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) {
        $excel.Quit()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [IO.Directory]::Delete($dir,$true)
}

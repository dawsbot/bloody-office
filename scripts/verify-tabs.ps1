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
        if ($book.RepairMode -or $book.Worksheets.Count -ne 4) { throw 'Tabs workbook integrity failure' }
        $source = $book.Worksheets.Item("West's & East")
        $totals = $book.Worksheets.Item('Totals')
        $trend = $book.Worksheets.Item('Revenue Trend')
        $support = $book.Worksheets.Item('Supporting')
        if ($source.Visible -ne 0 -or $support.Visible -ne 2 -or $book.ActiveSheet.Name -ne 'Totals') { throw 'Sheet visibility or active sheet' }
        if ($source.Range('D1').Value2 -ne 37 -or $source.Range('D2').Value2 -ne 37 -or $support.Range('A1').Value2 -ne 37) { throw 'Named range, table or hidden worksheet formula' }
        if ($book.Names.Item('Revenue').RefersToRange.Worksheet.Name -ne $source.Name) { throw 'Renamed range source' }
        $pivot = $totals.PivotTables(1)
        if (!$pivot.RefreshTable()) { throw 'Could not refresh from renamed source' }
        if ($totals.Range('B4').Value2 -ne 37) { throw 'Incorrect PivotTable total' }
        $series = $trend.ChartObjects(1).Chart.SeriesCollection(1)
        if ($series.Formula -notlike '*Revenue Trend*' -or $trend.Range('B2').Value2 -ne 12) { throw 'Renamed chart source' }
        Write-Output 'Verified renamed sheets, worksheet visibility, active sheet, formulas, names, table, PivotTable refresh and chart references'
        foreach ($obj in @($series,$pivot,$support,$trend,$totals,$source)) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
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

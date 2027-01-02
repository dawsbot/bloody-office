$ErrorActionPreference = 'Stop'
$dir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
[void][IO.Directory]::CreateDirectory($dir)
$inputFile = Join-Path $dir 'input.xlsx'
$savedFile = Join-Path $dir 'saved.xlsx'
$excel = $null
$book = $null
try {
    [IO.File]::WriteAllBytes($inputFile,[Convert]::FromBase64String($payload))
    # Only this instance is started and quit.
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3
    $excel.EnableEvents = $false
    Write-Output "Excel $($excel.Version) build $($excel.Build)"
    foreach ($file in $inputFile,$savedFile) {
        $book = $excel.Workbooks.Open($file,0,$false)
        $excel.CalculateFull()
        Write-Output "Opened $([IO.Path]::GetFileName($file))"
        if ($book.RepairMode) { throw 'Excel repaired the slicer workbook' }
        # Three slicer caches and the timeline cache.
        if ($book.SlicerCaches.Count -ne 4) { throw "SlicerCaches.Count $($book.SlicerCaches.Count)" }
        $region = $book.SlicerCaches.Item('Slicer_Region')
        $product = $book.SlicerCaches.Item('Slicer_Product')
        $table = $book.SlicerCaches.Item('Slicer_Region1')
        $timeline = $book.SlicerCaches.Item('NativeTimeline_Date')
        if ($region.PivotTables.Count -ne 2 -or $product.PivotTables.Count -ne 1) { throw 'Report connections' }
        if ($table.ListObject.Name -ne 'Table1') { throw 'Table slicer source' }
        Write-Output "Region: West $($region.SlicerItems.Item('West').Selected) East $($region.SlicerItems.Item('East').Selected) North $($region.SlicerItems.Item('North').Selected)"
        if (!$region.SlicerItems.Item('West').Selected -or $region.SlicerItems.Item('East').Selected -or $region.SlicerItems.Item('North').Selected) { throw 'Region selection' }
        $pear = $product.SlicerItems.Item('Pear').Selected
        if ($file -eq $inputFile -and (!$product.SlicerItems.Item('Apple').Selected -or $pear)) { throw 'Product selection' }
        if ($file -eq $savedFile -and !$pear) { throw 'Cleared Product selection' }
        $pivots = $book.Worksheets.Item('Pivot')
        $one = $pivots.PivotTables('PivotTable1').GetPivotData('Sum of Sales').Value2
        $two = $pivots.PivotTables('PivotTable2').GetPivotData('Sum of Sales').Value2
        Write-Output "Totals: PivotTable1 $one PivotTable2 $two"
        $want = if ($file -eq $inputFile) { 30 } else { 70 }
        if ($one -ne $want -or $two -ne 70) { throw 'Filtered pivot totals' }
        $state = $timeline.TimelineState
        Write-Output "Timeline: $($state.StartDate) to $($state.EndDate)"
        if ($state.StartDate.ToString('yyyy-MM-dd') -ne '2024-01-01' -or $state.EndDate.ToString('yyyy-MM-dd') -ne '2024-01-31') { throw 'Timeline range' }
        $list = $book.Worksheets.Item('Data').ListObjects.Item('Table1')
        $visible = 0
        foreach ($row in $list.DataBodyRange.Rows) { if (!$row.EntireRow.Hidden) { $visible += 1 } }
        Write-Output "Visible table rows: $visible"
        if ($visible -ne 2) { throw 'Table slicer rows' }
        if ($file -eq $inputFile) {
            $product.ClearManualFilter()
            $book.SaveAs($savedFile,51)
        }
        foreach ($obj in @($list,$state,$timeline,$table,$product,$region,$pivots)) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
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

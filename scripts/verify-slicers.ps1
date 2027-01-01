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
        if ($book.RepairMode -or $book.Worksheets.Count -ne 2) { throw 'Slicer workbook integrity failure' }
        $sheet = $book.Worksheets.Item('Orders')
        $pivot = $book.Worksheets.Item('Pivot 1').PivotTables(1)
        $cache = $book.SlicerCaches.Item(1)
        if ($cache.Slicers.Count -ne 1 -or $cache.SlicerItems.Count -ne 3) { throw 'Slicer item count' }
        $west = $cache.SlicerItems.Item('West')
        $south = $cache.SlicerItems.Item('South')
        $east = $cache.SlicerItems.Item('East')
        if ($file -eq $inputFile) {
            if (!$west.Selected -or !$south.Selected -or $east.Selected) { throw 'Imported slicer selection' }
            if ($pivot.TableRange2.Rows.Count -ne 4 -or $pivot.TableRange2.Cells.Item(4,2).Value2 -ne 30) { throw 'Initial group totals' }
            if ($sheet.Range('D1').Value2 -ne 30 -or $sheet.Range('E1').Text -ne '#REF!') { throw 'Initial GETPIVOTDATA' }
            $east.Selected = $true
            $west.Selected = $false
            $south.Selected = $false
        }
        $excel.CalculateFull()
        if ($west.Selected -or $south.Selected -or !$east.Selected) { throw 'Filtered slicer selection' }
        if ($pivot.TableRange2.Rows.Count -ne 3 -or $pivot.TableRange2.Cells.Item(3,2).Value2 -ne 17) { throw 'East group total' }
        if ($sheet.Range('D1').Value2 -ne 17 -or $sheet.Range('E1').Value2 -ne 17) { throw 'Filtered GETPIVOTDATA' }
        Write-Output 'Verified slicer selections, pivot totals and GETPIVOTDATA'
        foreach ($obj in @($east,$west,$south,$cache,$pivot,$sheet)) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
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

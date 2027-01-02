$ErrorActionPreference = 'Stop'
# Opens a workbook whose PivotChart Sheets made with Insert -> PivotChart.
# Sheet2 holds PivotTable1 (Sum of Units by Region, Product as a report
# filter) and one clustered column chart whose pivotSource names it.
# Excel must open the file without repair, bind the chart to PivotTable1,
# plot East 9, North 3, West 3, and replot East 4, West 2 when the Product
# filter is set to Pens through COM. Then the same on the copy Excel saved.
# This runner starts its own Excel and quits only that instance.
$dir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
[void][IO.Directory]::CreateDirectory($dir)
$inputFile = Join-Path $dir 'input.xlsx'
$savedFile = Join-Path $dir 'saved.xlsx'
$excel = $null
$book = $null

function Assert-Series($chart, $expected, $label) {
    $list = $chart.SeriesCollection()
    if ($list.Count -ne 1) { throw "$label has $($list.Count) series" }
    $series = $chart.SeriesCollection(1)
    $names = @($series.XValues)
    $values = @($series.Values)
    Write-Output "$label $($names -join ',') = $($values -join ',')"
    if ($names.Count -ne $expected.Count -or $values.Count -ne $expected.Count) { throw "$label has $($names.Count) points" }
    for ($i = 0; $i -lt $names.Count; $i++) {
        $key = [string]$names[$i]
        if (!$expected.Contains($key)) { throw "$label has unexpected category $key" }
        if ([double]$values[$i] -ne [double]$expected[$key]) { throw "$label $key returned $($values[$i])" }
    }
}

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
        if ($book.RepairMode) { throw "Excel repaired $([IO.Path]::GetFileName($file))" }
        $sheet = $book.Worksheets.Item('Sheet2')
        if ($sheet.ChartObjects().Count -ne 1) { throw "Expected one chart, found $($sheet.ChartObjects().Count)" }
        $chart = $sheet.ChartObjects(1).Chart
        $layout = $chart.PivotLayout
        if ($null -eq $layout) { throw 'The chart is not a PivotChart' }
        $name = $layout.PivotTable.Name
        if ($name -ne 'PivotTable1') { throw "PivotChart source is $name" }
        $pivot = $sheet.PivotTables('PivotTable1')
        [void]$pivot.RefreshTable()
        Assert-Series $chart ([ordered]@{ 'East' = 9; 'North' = 3; 'West' = 3 }) 'All products'
        $field = $pivot.PivotFields('Product')
        if ($field.Orientation -ne 3) { throw "Product orientation $($field.Orientation), expected xlPageField" }
        $field.CurrentPage = 'Pens'
        $chart.Refresh()
        Assert-Series $chart ([ordered]@{ 'East' = 4; 'West' = 2 }) 'Pens'
        $field.ClearAllFilters()
        $chart.Refresh()
        Assert-Series $chart ([ordered]@{ 'East' = 9; 'North' = 3; 'West' = 3 }) 'Cleared'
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

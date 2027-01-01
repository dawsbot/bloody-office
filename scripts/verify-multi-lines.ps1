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


    $book=$excel.Workbooks.Open($inputFile,0,$false)
    if ($book.RepairMode -or $book.Worksheets.Count -ne 2) { throw 'Bulk edit workbook integrity failure' }
    $sheet=$book.Worksheets.Item('Reference')
    $tab=$book.Worksheets.Item('Data')
    $tab.Activate()
    $excel.CalculateFull()
    if ($sheet.Range('A1').Value2 -ne 38 -or $sheet.Range('B1').Value2 -ne 4) { throw 'Bulk edit formulas' }
    if ($tab.Range('F3').MergeArea.Address() -ne '$F$3:$H$8' -or $tab.Range('F3').Value2 -ne 'Heading') { throw 'Bulk edit merge' }
    $window=$excel.ActiveWindow
    if (!$window.FreezePanes -or $window.SplitColumn -ne 2 -or $window.SplitRow -ne 6) { throw 'Bulk edit pane' }
    $book.SaveAs($savedFile,51)
    # All subsequent native comparisons are discarded.
    $case=0
    foreach ($action in 'insertRow','removeRow','insertCol','removeCol') {
        foreach ($spec in '1:2','2:4','3:4','4:5','5:7','7:8','8:9','9:11') {
            $case++
            $tab=$book.Worksheets.Add()
            $tab.Name="Case$case"
            $tab.Range('B3:F8').Value2=2.0
            $tab.Range('B3').Value2=4.0
            $tab.Range('H3:J6').Merge()
            $tab.Range('H3').Value2='Heading'
            $tab.Rows.Item(2).RowHeight=25.0
            $tab.Columns.Item(2).ColumnWidth=25.0
            $window=$excel.ActiveWindow
            $window.SplitColumn=3
            $window.SplitRow=4
            $window.FreezePanes=$true
            $sheet.Range("A$case").Formula="=SUM(Case$case!" + '$B$3:$F$8)'
            $sheet.Range("B$case").Formula="=Case$case!" + '$B$3'
            $indices=$spec.Split(':')
            $left=[int]$indices[0]
            $right=[int]$indices[1]
            $block=$tab.Range($tab.Cells.Item($left,$left),$tab.Cells.Item($right,$right))
            if ($action -eq 'insertRow') { [void]$block.EntireRow.Insert() }
            if ($action -eq 'removeRow') { [void]$block.EntireRow.Delete() }
            if ($action -eq 'insertCol') { [void]$block.EntireColumn.Insert() }
            if ($action -eq 'removeCol') { [void]$block.EntireColumn.Delete() }
            $range=$sheet.Range("A$case").Formula.Replace("Case$case!",'').Replace('$','')
            $point=$sheet.Range("B$case").Formula.Replace("Case$case!",'').Replace('$','')
            $sum=$sheet.Range("A$case").Text
            $sizes=@()
            for ($j=1;$j -le 5;$j++) { $sizes+="$($tab.Rows.Item($j).RowHeight)/$($tab.Columns.Item($j).ColumnWidth)" }
            $expected=[string]$sheet.Cells.Item($case,4).Value2
            $anchor=$expected.Split("`t")[7].Split(':')[0]
            $merge=$tab.Range($anchor).MergeArea.Address().Replace('$','')
            $actual=@($action,$spec,$range,$point,$sum,"$($window.SplitColumn),$($window.SplitRow)",($sizes -join ','),$merge) -join "`t"
            if ($actual -ne $expected) { throw "Bulk case $case expected $expected got $actual" }
        }
    }
    if ($case -ne 32) { throw 'Incomplete bulk baseline' }
    foreach ($action in 'insertRow','removeRow','insertCol','removeCol') {
        $tab=$book.Worksheets.Add()
        $tab.Name=$action
        $tab.Range('B3').Value2='Units'
        $tab.Range('C3').Value2='Price'
        $tab.Range('D3').Value2='Tax'
        $tab.Range('E3').Value2='Total'
        $tab.Range('B4:D8').Value2=4.0
        $table=$tab.ListObjects.Add(1,$tab.Range('B3:E8'),$null,1)
        $tab.Range('E4:E8').Formula='=[@Units]*[@Price]+[@Tax]'
        if ($action -eq 'insertRow') { [void]$tab.Range('4:5').EntireRow.Insert() }
        if ($action -eq 'removeRow') { [void]$tab.Range('4:5').EntireRow.Delete() }
        if ($action -eq 'insertCol') { [void]$tab.Range('C:D').EntireColumn.Insert() }
        if ($action -eq 'removeCol') { [void]$tab.Range('C:D').EntireColumn.Delete() }
        $headers=@()
        foreach ($field in $table.ListColumns) { $headers+=$field.Name }
        $bounds=switch ($action) {
            insertRow { 'B3:E10' }
            removeRow { 'B3:E6' }
            insertCol { 'B3:G8' }
            removeCol { 'B3:C8' }
        }
        $expected=switch ($action) {
            insertCol { 'Units,Column1,Column2,Price,Tax,Total' }
            removeCol { 'Units,Total' }
            default { 'Units,Price,Tax,Total' }
        }
        if (($headers -join ',') -ne $expected -or $table.Range.Address().Replace('$','') -ne $bounds) {
            throw "Bulk table $action got $($table.Range.Address()) $($headers -join ',')"
        }
    }
    Write-Output 'Verified bulk formulas, pane, merged cells and 36 native edits'
    $book.Close($false)
    $book=$null
    Write-Output "OUTPUT $([Convert]::ToBase64String([IO.File]::ReadAllBytes($savedFile)))"
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    foreach ($obj in @($tab,$sheet,$excel)) {
        if ($obj) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [IO.Directory]::Delete($dir,$true)
}

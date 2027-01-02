$ErrorActionPreference = 'Stop'
# Opens a workbook Sheets saved after Insert Cells moved the Orders table
# down a row (A1:F1), added a table row (B6:E6) and a Column1 field
# (D4:D10), then runs Excel's own Insert and Delete Cells on a fresh Orders
# table (B3:E7) and compares each result with what Sheets does.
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
    $book = $excel.Workbooks.Open($inputFile,0,$false)
    if ($book.RepairMode -or $book.Worksheets.Count -ne 2) { throw 'Excel repaired the shifted table workbook' }
    $tab = $book.Worksheets.Item('Data')
    $report = $book.Worksheets.Item('Report')
    if ($tab.ListObjects.Count -ne 1) { throw "Expected one table, found $($tab.ListObjects.Count)" }
    $table = $tab.ListObjects.Item('Orders')
    $excel.CalculateFull()
    if (!$table.ShowTotals -or $table.Range.Address(0,0) -ne 'B4:F10') { throw "Wrong table range $($table.Range.Address(0,0))" }
    # Excel reports a table's filter range as the whole table, totals row included.
    if ($table.AutoFilter -and $table.AutoFilter.Range.Address(0,0) -notin @('B4:F9','B4:F10')) { throw "Wrong autofilter $($table.AutoFilter.Range.Address(0,0))" }
    $titles = @('Code','Units','Column1','Price','Total')
    for ($i = 0; $i -lt 5; $i++) {
        if ($table.ListColumns.Item($i+1).Name -ne $titles[$i]) { throw "Column $($i+1) is $($table.ListColumns.Item($i+1).Name)" }
    }
    for ($r = 5; $r -le 9; $r++) {
        $cell = $tab.Cells.Item($r,6)
        if (!$cell.HasFormula -or $cell.Formula -ne '=[@Units]*[@Price]') { throw "F$r has $($cell.Formula)" }
    }
    $formulas = @('=SUM(Orders[Units])','=SUM(Orders[Total])','=SUM(Orders[[Units]:[Total]])','=SUM(Orders[[Code]:[Price]])','=SUM(Orders[[Units]:[Price]])','=SUM(Orders[[#Totals],[Total]])')
    $values = @(22,44,74,30,30,44)
    for ($i = 0; $i -lt 6; $i++) {
        $cell = $report.Cells.Item($i+1,1)
        if ($cell.Formula -ne $formulas[$i] -or $cell.Value2 -ne $values[$i]) { throw "Report A$($i+1) is $($cell.Formula) = $($cell.Text)" }
    }
    Write-Output 'Verified the moved and grown table, its columns, calculated column and structured references'
    $book.SaveAs($savedFile,51)
    # Excel's own Insert and Delete Cells on B3:E7, against Sheets' result:
    # the table's new range, or refused, its column names when given, and
    # whether it has a totals row. A sixth field starts the table with a
    # totals row (B3:E8) and says whether Sheets keeps it ('on') or removes
    # it ('off'). A seventh puts 'below' in B10 and names the cell Sheets
    # moves it to. Close without saving after.
    $cases = @(
        @('A1:F2','insert','down','B5:E9',''), @('B1:E1','delete','up','B2:E6',''), @('A3:A7','insert','right','C3:F7',''),
        @('B5:E6','insert','down','B3:E9',''), @('C3:D7','insert','right','B3:G7','Code Column1 Column2 Units Price Total'),
        @('B4:E5','delete','up','B3:E5',''), @('C3:C7','delete','left','B3:D7','Code Price Total'), @('C1','insert','down','refused',''),
        @('B1:C1','delete','up','refused',''), @('A2:A5','insert','right','refused',''), @('C4:C6','insert','right','refused',''),
        @('B3:E3','delete','up','refused',''), @('B4:E7','delete','up','B3:E4','Code Units Price Total','','B7'), @('B2:E4','delete','up','refused',''),
        @('A3:B7','delete','left','refused',''), @('B3:E7','delete','left','refused',''), @('B8:E8','delete','up','B3:E7','Code Units Price Total','off'),
        @('B4:E7','delete','up','B3:E5','Code Units Price Total','on','B8'))
    $failed = 0
    foreach ($case in $cases) {
        if ($tab.ListObjects.Count) { [void]$tab.ListObjects.Item(1).Unlist() }
        [void]$tab.Cells.Clear()
        $tab.Range('B3').Value2 = 'Code'
        $tab.Range('C3').Value2 = 'Units'
        $tab.Range('D3').Value2 = 'Price'
        $tab.Range('E3').Value2 = 'Total'
        for ($j = 4; $j -le 7; $j++) {
            $tab.Cells.Item($j,2).Value2 = "item$j"
            $tab.Cells.Item($j,3).Value2 = [double]$j
            $tab.Cells.Item($j,4).Value2 = 2.0
        }
        $t = $tab.ListObjects.Add(1,$tab.Range('B3:E7'),$null,1)
        $t.Name = 'Orders'
        $tab.Range('E4:E7').Formula = '=[@Units]*[@Price]'
        $totals = $case.Count -gt 5 -and $case[5] -ne ''
        $marker = if ($case.Count -gt 6) { $case[6] } else { '' }
        if ($marker) { $tab.Range('B10').Value2 = 'below' }
        if ($totals) { $t.ShowTotals = $true }
        $expect = $case[3]
        $expectMarker = if ($marker -and $expect -ne 'refused') { "below at $marker" } else { '' }
        $expectTotals = if ($expect -eq 'refused') { '' } elseif ($totals -and $case[5] -eq 'on') { 'totals on' } else { 'totals off' }
        $shift = switch ($case[2]) { 'down' { -4121 } 'right' { -4161 } 'up' { -4162 } 'left' { -4159 } }
        $got = ''
        try {
            if ($case[1] -eq 'insert') { [void]$tab.Range($case[0]).Insert($shift) } else { [void]$tab.Range($case[0]).Delete($shift) }
            $got = $tab.ListObjects.Item(1).Range.Address(0,0)
        } catch { $got = 'refused' }
        $names = ''
        $gotTotals = ''
        $gotMarker = ''
        if ($got -ne 'refused') {
            $after = $tab.ListObjects.Item(1)
            $names = (@($after.ListColumns | ForEach-Object { $_.Name }) -join ' ')
            $gotTotals = if ($after.ShowTotals) { 'totals on' } else { 'totals off' }
            if ($marker) {
                $found = $tab.Range('B1:B20').Find('below')
                $gotMarker = if ($found) { "below at $($found.Address(0,0))" } else { 'below gone' }
            }
        }
        $label = "$($case[0]) $($case[1]) $($case[2])$(if ($totals) { ' (with totals row)' })"
        if ($got -eq $expect -and ($case[4] -eq '' -or $names -eq $case[4]) -and $gotTotals -eq $expectTotals -and $gotMarker -eq $expectMarker) { Write-Output "Same: $label -> $got $names $gotTotals $gotMarker" }
        else { Write-Output "DIFFERENT: $label Excel $got $names $gotTotals $gotMarker, Sheets $expect $($case[4]) $expectTotals $expectMarker"
            $failed++ }
    }
    $book.Close($false)
    $book = $null
    if ($failed) { throw "$failed Insert or Delete Cells cases differ from Excel" }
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

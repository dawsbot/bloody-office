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
    if ($book.RepairMode -or $book.Worksheets.Count -ne 2) { throw 'Table workbook integrity failure' }
    $sheet=$book.Worksheets.Item('Report')
    $tab=$book.Worksheets.Item('Data')
    $table=$tab.ListObjects.Item('Orders')
    $excel.CalculateFull()
    if (!$table.ShowTotals -or $table.Range.Address() -ne '$B$3:$E$8') { throw 'Wrong table layout' }
    $titles=if ($edited) { @('Units','Column1','Price','Total') } else { @('Code','Units','Price','Total') }
    $expected=if ($edited) { @(16,32,54,'#REF!',22,32) } else { @(22,44,74,30,30,44) }
    for ($i=0;$i -lt 4;$i++) {
        if ($table.ListColumns.Item($i+1).Name -ne $titles[$i]) { throw "Unexpected column $i" }
        if (!$tab.Cells.Item($i+4,5).HasFormula) { throw "Calculated column lost formula at row $($i+4)" }
    }
    for ($i=0;$i -lt 6;$i++) {
        $cell=$sheet.Cells.Item($i+1,1)
        $value=if ($edited -and $i -eq 3) { $cell.Text } else { $cell.Value2 }
        if (!$cell.HasFormula -or $value -ne $expected[$i]) { throw "Unexpected $($cell.Formula) $($cell.Text), expected $($expected[$i])" }
    }
    Write-Output "Verified table bounds, names, calculated columns, totals and cross-sheet references (edited=$edited)"
    $book.SaveAs($savedFile,51)
    if ($edited) {
        $book.Close($false)
        $book=$null
        Write-Output "OUTPUT $([Convert]::ToBase64String([IO.File]::ReadAllBytes($savedFile)))"
        return
    }
    # Compare the fixture with Excel's own operations. Close without
    # saving this second sequence so only the input workbook is returned.
    $case=0
    $sheet.Range('A1:A6').ColumnWidth=20.0
    foreach ($totals in $false,$true) {
        foreach ($action in 'insertRow','removeRow','insertCol','removeCol') {
            $lines=if ($action.EndsWith('Row')) { @(2,3,4,5,7,8,9) } else { @(1,2,3,4,5,6) }
            foreach ($line in $lines) {
                if ($action -eq 'removeRow' -and $line -eq 3) { continue }
                if ($tab.ListObjects.Count) { [void]$tab.ListObjects.Item(1).Unlist() }
                [void]$tab.Cells.Clear()
                $tab.Range('B3').Value2='Code'
                $tab.Range('C3').Value2='Units'
                $tab.Range('D3').Value2='Price'
                $tab.Range('E3').Value2='Total'
                for ($j=4;$j -le 7;$j++) {
                    $tab.Cells.Item($j,2).Value2="item$j"
                    $tab.Cells.Item($j,3).Value2=[double]$j
                    $tab.Cells.Item($j,4).Value2=2.0
                }
                $table=$tab.ListObjects.Add(1,$tab.Range('B3:E7'),$null,1)
                $table.Name='Orders'
                $tab.Range('E4:E7').Formula='=[@Units]*[@Price]'
                if ($totals) {
                    $table.ShowTotals=$true
                    $table.ListColumns.Item(3).TotalsCalculation=1
                    $table.ListColumns.Item(4).TotalsCalculation=1
                }
                $i=1
                foreach ($expr in 'Orders[Units]','Orders[Total]','Orders[[Units]:[Total]]','Orders[[Code]:[Price]]','Orders[[Units]:[Price]]','Orders[[#Totals],[Total]]') {
                    $sheet.Cells.Item($i,1).Formula="=SUM($expr)"
                    $i++
                }
                if ($action -eq 'insertRow') { [void]$tab.Rows.Item($line).Insert() }
                if ($action -eq 'removeRow') { [void]$tab.Rows.Item($line).Delete() }
                if ($action -eq 'insertCol') { [void]$tab.Columns.Item($line).Insert() }
                if ($action -eq 'removeCol') { [void]$tab.Columns.Item($line).Delete() }
                $excel.CalculateFull()
                $case++
                $fields=([string]$sheet.Cells.Item($case,3).Value2).Split("`t")
                $address=$table.Range.Address().Replace('$','')
                if ([string]$totals -ne $fields[0] -or $action -ne $fields[1] -or $line -ne [int]$fields[2]) { throw "Invalid case $case" }
                if ($address -ne $fields[3] -or [string]$table.ShowTotals -ne $fields[4]) { throw "Wrong layout for $case" }
                $titles=@()
                for ($i=1;$i -le $table.ListColumns.Count;$i++) { $titles+=$table.ListColumns.Item($i).Name }
                if (($titles -join ',') -ne $fields[5]) { throw "Wrong fields for $case" }
                $first=$table.DataBodyRange.Cells.Item(1,$table.ListColumns.Count).Formula
                if ([string]$first -ne $fields[6]) { throw "Unexpected calculated column $first at $case" }
                for ($i=1;$i -le 6;$i++) {
                    $value=$sheet.Cells.Item($i,1).Text
                    if ($value -ne $fields[$i+6]) { throw "Got $value at case $case item $i" }
                }
            }
        }
    }
    if ($case -ne 50) { throw 'Missing table edit cases' }
    Write-Output 'Verified 50 native table edits and 300 structured reference results'
    $book.Close($false)
    $book=$null
    Write-Output "OUTPUT $([Convert]::ToBase64String([IO.File]::ReadAllBytes($savedFile)))"
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    foreach ($obj in @($table,$tab,$sheet,$excel)) {
        if ($obj) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [IO.Directory]::Delete($dir,$true)
}

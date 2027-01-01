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
    if ($book.RepairMode -or $book.Worksheets.Count -ne 2) { throw 'Filter workbook integrity failure' }
    $sheet=$book.Worksheets.Item('Report')
    $tab=$book.Worksheets.Item('Data')
    $table=$tab.ListObjects.Item('Orders')
    $excel.CalculateFull()
    if ($table.Range.Address() -ne '$B$3:$E$9' -or !$table.AutoFilter.Filters.Item(3).On) { throw 'Filter moved to wrong column' }
    if ($table.AutoFilter.Filters.Item(3).Criteria1 -ne '=East' -or $sheet.Range('A1').Value2 -ne 10) { throw 'Invalid filter values' }
    for ($i=1;$i -le 10;$i++) {
        if ($tab.Rows.Item($i).Hidden -ne ($i -in 5,8,9)) { throw "Incorrect visibility at row $i" }
    }
    $book.SaveAs($savedFile,51)
    # Recreate the independent baseline after saving, then discard the edits.
    $case=0
    foreach ($action in 'insertRow','removeRow','insertCol','removeCol') {
        $lines=if ($action.EndsWith('Row')) { @(2,4,5,6,7,8,9) } else { @(1,2,3,4,5,6) }
        foreach ($line in $lines) {
            [void]$tab.Delete()
            $tab=$book.Worksheets.Add()
            $tab.Name='Data'
            $tab.Range('B3').Value2='Sales'
            $tab.Range('C3').Value2='Region'
            $tab.Range('D3').Value2='Product'
            $regions=@('East','West','East','North','South')
            for ($j=4;$j -le 8;$j++) {
                $tab.Cells.Item($j,2).Value2=[double]$j
                $tab.Cells.Item($j,3).Value2=[string]$regions[$j-4]
                $tab.Cells.Item($j,4).Value2="item$j"
            }
            $table=$tab.ListObjects.Add(1,$tab.Range('B3:D8'),$null,1)
            $table.Name='Orders'
            $sheet.Range('A1').Formula='=SUBTOTAL(109,Orders[Sales])'
            [void]$table.Range.AutoFilter(2,'East')
            if ($action -eq 'insertRow') { [void]$tab.Rows.Item($line).Insert() }
            if ($action -eq 'removeRow') { [void]$tab.Rows.Item($line).Delete() }
            if ($action -eq 'insertCol') { [void]$tab.Columns.Item($line).Insert() }
            if ($action -eq 'removeCol') { [void]$tab.Columns.Item($line).Delete() }
            $excel.CalculateFull()
            $filters=@()
            $hidden=@()
            for ($i=1;$i -le $table.AutoFilter.Filters.Count;$i++) {
                $f=$table.AutoFilter.Filters.Item($i)
                if ($f.On) { $filters+="$i$($f.Criteria1)" }
            }
            for ($i=1;$i -le 10;$i++) { if ($tab.Rows.Item($i).Hidden) { $hidden+=$i } }
            $case++
            $fields=([string]$sheet.Cells.Item($case,3).Value2).Split("`t")
            if ($action -ne $fields[0] -or $line -ne [int]$fields[1]) { throw "Unexpected baseline at $case" }
            if ($table.Range.Address().Replace('$','') -ne $fields[2] -or ($filters -join ',') -ne $fields[3]) { throw "Wrong table or filter at $case" }
            if (($hidden -join ',') -ne $fields[4] -or $sheet.Range('A1').Text -ne $fields[5]) { throw "Wrong result at $case" }
        }
    }
    if ($case -ne 26) { throw 'Incomplete baseline' }
    Write-Output 'Verified table filters, hidden rows, SUBTOTAL and 26 native Excel edits'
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

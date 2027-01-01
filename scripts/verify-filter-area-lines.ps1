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
    if ($book.RepairMode -or $book.Worksheets.Count -ne 2) { throw 'Filter area workbook integrity failure' }
    $sheet=$book.Worksheets.Item('Reference')
    $tab=$book.Worksheets.Item('Data')
    if ($tab.AutoFilter.Range.Address() -ne '$B$3:$E$9' -or $tab.AutoFilter.Filters.Item(1).Criteria1 -ne '>=5' -or
        $tab.AutoFilter.Filters.Item(3).Criteria1 -ne '<>North') { throw 'Incorrect shifted worksheet criteria' }
    for ($i=1;$i -le 10;$i++) {
        if ($tab.Rows.Item($i).Hidden -ne ($i -in 4,8)) { throw "Incorrect visibility at row $i" }
    }
    $book.SaveAs($savedFile,51)
    # Recreate independent Excel comparisons in memory only.
    $case=0
    foreach ($kind in 'value','compare','rank','single') {
        foreach ($action in 'insertRow','removeRow','insertCol','removeCol') {
            $lines=if ($action.EndsWith('Row')) { @(2,3,4,5,6,7,8,9) } else { @(1,2,3,4,5) }
            foreach ($line in $lines) {
                $case++
                [void]$tab.Delete()
                $tab=$book.Worksheets.Add()
                $tab.Name="Case$case"
                $tab.Range('B3').Value2='Sales'
                if ($kind -eq 'single') {
                    $tab.Range('B4').Value2=4.0
                    [void]$tab.Range('B3:B4').AutoFilter(1,'>=5')
                } else {
                    $tab.Range('C3').Value2='Region'
                    $tab.Range('D3').Value2='Product'
                    $regions=@('East','West','East','North','South')
                    for ($j=4;$j -le 8;$j++) {
                        $tab.Cells.Item($j,2).Value2=[double]$j
                        $tab.Cells.Item($j,3).Value2=[string]$regions[$j-4]
                        $tab.Cells.Item($j,4).Value2="item$j"
                    }
                    if ($kind -eq 'value') { [void]$tab.Range('B3:D8').AutoFilter(2,'East') }
                    if ($kind -eq 'compare') {
                        [void]$tab.Range('B3:D8').AutoFilter(1,'>=5')
                        [void]$tab.Range('B3:D8').AutoFilter(2,'<>North')
                    }
                    if ($kind -eq 'rank') { [void]$tab.Range('B3:D8').AutoFilter(1,'3',3) }
                }
                if ($action -eq 'insertRow') { [void]$tab.Rows.Item($line).Insert() }
                if ($action -eq 'removeRow') { [void]$tab.Rows.Item($line).Delete() }
                if ($action -eq 'insertCol') { [void]$tab.Columns.Item($line).Insert() }
                if ($action -eq 'removeCol') { [void]$tab.Columns.Item($line).Delete() }
                $ref='-'
                if ($tab.AutoFilterMode) { $ref=$tab.AutoFilter.Range.Address().Replace('$','') }
                $filters=@()
                $hidden=@()
                for ($i=1;$i -le $tab.AutoFilter.Filters.Count;$i++) {
                    $f=$tab.AutoFilter.Filters.Item($i)
                    if ($f.On) { $filters+="$i$($f.Criteria1)" }
                }
                for ($i=1;$i -le 10;$i++) { if ($tab.Rows.Item($i).Hidden) { $hidden+=$i } }
                if (!$filters.Count) { $filters+='-' }
                if (!$hidden.Count) { $hidden+='-' }
                $expected=[string]$sheet.Cells.Item($case,2).Value2
                $actual=@($kind,$action,$line,$ref,($filters -join ','),($hidden -join ',')) -join "`t"
                if ($actual -ne $expected) { throw "Filter comparison $case expected $expected got $actual" }
            }
        }
    }
    if ($case -ne 104) { throw 'Incomplete baseline' }
    Write-Output 'Verified imported AutoFilter, hidden rows and 104 native Excel edits'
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

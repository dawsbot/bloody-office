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
    $sheet=$book.Worksheets.Item('Reference')
    $tab=$book.Worksheets.Item('Data')
    Write-Output "A:D widths $($tab.Columns.Item(1).ColumnWidth),$($tab.Columns.Item(2).ColumnWidth),$($tab.Columns.Item(3).ColumnWidth),$($tab.Columns.Item(4).ColumnWidth) Open pane $($excel.ActiveWindow.FreezePanes) $($excel.ActiveWindow.SplitColumn),$($excel.ActiveWindow.SplitRow)"
    $sheet.Activate()
    $tab.Activate()
    $window=$excel.ActiveWindow
    $cf=$tab.Cells.FormatConditions.Item(1)
    $dv=$tab.Cells.SpecialCells(-4174)
    if ($cf.AppliesTo.Address() -ne '$C$4:$F$8' -or $cf.Formula1 -ne '=C4>0') { throw 'Conditional format moved incorrectly' }
    if ($dv.Address() -ne '$C$4:$F$8' -or $dv.Cells.Item(1,1).Validation.Formula1 -ne '=C4>0' -or
        $dv.Cells.Item(1,1).Validation.InputMessage -ne 'Positive numbers') { throw 'Validation moved incorrectly' }
    if ($tab.PageSetup.PrintArea -ne '$C$4:$F$8' -or $tab.PageSetup.PrintTitleRows -ne '$2:$3' -or
        $tab.PageSetup.PrintTitleColumns -ne '$B:$C') { throw 'Print bounds moved incorrectly' }
    if (!$window.FreezePanes -or $window.SplitColumn -ne 2 -or $window.SplitRow -ne 3) { throw "Freeze pane moved incorrectly $($window.FreezePanes) $($window.SplitColumn),$($window.SplitRow)" }
    if ($tab.Rows.Item(3).RowHeight -ne 29 -or $tab.Rows.Item(4).RowHeight -ne 34 -or
        [math]::Abs($tab.Columns.Item(3).ColumnWidth-25) -gt 1 -or
        [math]::Abs($tab.Columns.Item(4).ColumnWidth-32) -gt 1) { throw 'Custom dimensions moved incorrectly' }
    $mixed=$book.Worksheets.Item('Mixed')
    foreach ($row in 3,5) {
        $cell=$mixed.Cells.Item($row,2)
        $cf=$cell.FormatConditions.Item(1)
        $formula=if ($row -eq 3) { '=AND(B3>0,$B$3<100,C5>2)' } else { '=AND(B5>0,$B$3<100,C6>2)' }
        $address=if ($row -eq 3) { '$B$3:$D$4' } else { '$B$5:$D$5' }
        if ($cf.AppliesTo.Address() -ne $address -or $cf.Formula1 -ne $formula -or $cell.Validation.Formula1 -ne $formula) {
            throw "Mixed reference split $row at $($cf.AppliesTo.Address()) got $($cf.Formula1) and $($cell.Validation.Formula1)"
        }
    }
    $book.SaveAs($savedFile,51)
    $case=0
    foreach ($action in 'insertRow','removeRow','insertCol','removeCol') {
        foreach ($line in 1,2,3,4,5,7,8) {
            $case++
            $tab=$book.Worksheets.Add()
            $tab.Name="Case$case"
            $tab.Range('B3:E7').Value2=4.0
            $tab.Range('B3:E7').Validation.Add(7,1,1,'=B3>0')
            $rule=$tab.Range('B3:E7').FormatConditions.Add(2,1,'=B3>0')
            $rule.Font.Bold=$true
            $tab.PageSetup.PrintArea='$B$3:$E$7'
            $tab.PageSetup.PrintTitleRows='$1:$2'
            $tab.PageSetup.PrintTitleColumns='$A:$B'
            $tab.Rows.Item(2).RowHeight=29.0
            $tab.Rows.Item(3).RowHeight=34.0
            $tab.Columns.Item(2).ColumnWidth=25.0
            $tab.Columns.Item(3).ColumnWidth=32.0
            $window=$excel.ActiveWindow
            $window.SplitColumn=1
            $window.SplitRow=2
            $window.FreezePanes=$true
            if ($action -eq 'insertRow') { [void]$tab.Rows.Item($line).Insert() }
            if ($action -eq 'removeRow') { [void]$tab.Rows.Item($line).Delete() }
            if ($action -eq 'insertCol') { [void]$tab.Columns.Item($line).Insert() }
            if ($action -eq 'removeCol') { [void]$tab.Columns.Item($line).Delete() }
            $cf=$tab.Cells.FormatConditions.Item(1)
            $dv=$tab.Cells.SpecialCells(-4174)
            $sizes=@()
            for ($j=1;$j -le 4;$j++) { $sizes+="$($tab.Rows.Item($j).RowHeight)/$($tab.Columns.Item($j).ColumnWidth)" }
            $observed = @($action,$line,$cf.AppliesTo.Address(),$cf.Formula1,$dv.Address(),
                $dv.Cells.Item(1,1).Validation.Formula1,$tab.PageSetup.PrintArea,$tab.PageSetup.PrintTitleRows,
                $tab.PageSetup.PrintTitleColumns,"$($window.SplitColumn),$($window.SplitRow)",($sizes -join ','))
            $actual = ($observed -join "`t").Replace('$','')
            $expected = [string]$sheet.Cells.Item($case,2).Value2
            if ($actual -ne $expected) { throw "Layout case $case expected $expected actual $actual" }
        }
    }
    Write-Output "Verified imported layout and $case independent structural edits"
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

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
        if ($book.RepairMode -or $book.Worksheets.Count -ne 2) { throw 'Structural edits workbook integrity failure' }
        $sheet=$book.Worksheets.Item('Report')
        $sales=$book.Worksheets.Item("O'Brien")
        $expected=@(16,5,16,7,18,5,-1,'#REF!',0)
        for ($i=0;$i -lt $expected.Count;$i++) {
            $cell=$sheet.Cells.Item($i+1,1)
            $value=if ($i -eq 7) { $cell.Text } else { $cell.Value2 }
            if (!$cell.HasFormula -or $value -ne $expected[$i]) { throw "Unexpected $($cell.Formula) $($cell.Text)" }
        }
        if ($sales.Range('D5').Value2 -ne 18) { throw 'Local formula failure' }
        if ($book.Names.Item('Revenue').RefersToRange.Address() -ne '$C$3:$C$4') { throw 'Workbook name moved' }
        if ($sheet.Names.Count -ne 1 -or $sheet.Names.Item(1).RefersTo -notlike '*!#REF!') { throw 'Local name scope or target changed' }
        Write-Output 'Verified workbook and local names, cross-sheet ranges, deleted references and indirect text'
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,51) }
        else {
            # Run the independent Excel actions in memory and discard them.
            $missing=[Type]::Missing
            $prev=$sales
            foreach ($name in 'Jan','Feb','Mar','Apr') {
                $tab=$book.Worksheets.Add($missing,$prev)
                $tab.Name=[string]$name
                $prev=$tab
            }
            $jan=$book.Worksheets.Item('Jan')
            $row=1
            foreach ($action in 'insertRow','removeRow','insertCol','removeCol') {
                $last=$row+24
                for ($i=$row;$i -lt $last;$i++) {
                    $fields=([string]$sheet.Cells.Item($i,3).Value2).Split("`t")
                    if ($fields[0] -ne $action) { throw "Baseline at row $i" }
                    $sheet.Cells.Item($i,5).Formula="=SUM($($fields[1]))"
                }
                if ($action -eq 'insertRow') { [void]$jan.Rows.Item(2).Insert() }
                if ($action -eq 'removeRow') { [void]$jan.Rows.Item(2).Delete() }
                if ($action -eq 'insertCol') { [void]$jan.Columns.Item(2).Insert() }
                if ($action -eq 'removeCol') { [void]$jan.Columns.Item(2).Delete() }
                for ($i=$row;$i -lt $last;$i++) {
                    $fields=([string]$sheet.Cells.Item($i,3).Value2).Split("`t")
                    $actual=$sheet.Cells.Item($i,5).Formula
                    if ($actual -ne $fields[2]) { throw "After $action got $actual expected $($fields[2])" }
                }
                $row=$last
            }
            Write-Output 'Verified 96 native Excel row and column insertions and deletions'
        }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sales)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet)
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

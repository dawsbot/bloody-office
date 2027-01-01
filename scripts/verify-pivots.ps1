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
        if ($book.RepairMode -or $book.Worksheets.Count -ne 7) { throw 'Pivot workbook integrity failure' }
        $ranges = @('A1:C6','A1:D5','A1:E7','A1:G8','A1:L9','A1:G8')
        for ($i=1;$i -le 6;$i++) {
            $sheet=$book.Worksheets.Item($i+1)
            $pivot=$sheet.PivotTables(1)
            if (!$pivot.RefreshTable()) { throw "Refresh failed for pivot $i" }
            $range=$pivot.TableRange2
            $address=$range.Address().Replace('$','')
            $total=$range.Cells.Item($range.Rows.Count,$range.Columns.Count).Value2
            Write-Output "Layout $i $address total $total"
            if ($address -ne $ranges[$i-1]) { throw "Unexpected range $address" }
            $expected = if ($i -eq 5) {18} elseif ($i -eq 6) {6} else {36}
            if ($total -ne $expected) { throw "Grand total for layout $i" }
            if ($i -eq 5 -and ($sheet.Range('K7').Value2 -ne 12 -or $sheet.Range('L7').Value2 -ne 6)) {
                throw 'Incorrect grouped values'
            }
            if ($i -eq 6 -and $sheet.Range('G6').Value2 -ne 4) { throw 'Incorrect weighted average' }
            foreach ($obj in @($range,$pivot,$sheet)) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
        }
        $excel.CalculateFull()
        $expected = @(36,6,8,4)
        for ($j=0;$j -lt 4;$j++) {
            $cell = $book.Worksheets.Item(1).Cells.Item(1,65+$j)
            if (!$cell.HasFormula -or $cell.Value2 -ne $expected[$j]) { throw "GETPIVOTDATA $j returned $($cell.Text)" }
        }
        Write-Output 'Verified four multi-field GETPIVOTDATA results'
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

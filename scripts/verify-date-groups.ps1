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
        if ($book.RepairMode -or $book.Worksheets.Count -ne 9) { throw 'Date-group workbook integrity failure' }
        $data = $book.Worksheets.Item('Sales')
        $ranges=@('A1:B5','A1:B6','A1:B6','A1:C7','A1:C7','A1:D7','A1:C6','A1:D7')
        $axes=@('Years (When)','Quarters (When)','Months (When)','Years (When),Quarters (When)','Years (When),Months (When)','Years (When),Months (When)','Quarters (When),Months (When)','Years (When),Quarters (When),Months (When)')
        $expected=@(10,9,9,3,3,2,9,7)
        for ($i=0;$i -lt 8;$i++) {
            $sheet=$book.Worksheets.Item($i+2)
            $pivot=$sheet.PivotTables(1)
            if (!$pivot.RefreshTable()) { throw "Failed to refresh pivot $i" }
            $range=$pivot.TableRange2
            $address=$range.Address().Replace('$','')
            $fields = @()
            # COM enumerates row fields in cache order. Check the displayed hierarchy.
            foreach ($f in $pivot.RowFields()) {
                $position = [int]$f.Position
                if ($position -lt 1 -or $range.Cells.Item(1,$position).Value2 -ne $f.Name) { throw "Incorrect position for $($f.Name)" }
            }
            for ($j=1;$j -le $pivot.RowFields().Count;$j++) { $fields += $range.Cells.Item(1,$j).Value2 }
            $labels=$fields -join ','
            $total=$range.Cells.Item($range.Rows.Count,$fields.Count+1).Value2
            Write-Output "Pivot $i $address fields $labels total $total"
            if ($labels -ne $axes[$i] -or $address -ne $ranges[$i]) { throw "Unexpected date grouping $i" }
            if (($i -ne 5 -and $total -ne 27) -or ($i -eq 5 -and $total -ne 4.5)) { throw "Unexpected date group total $i" }
            foreach ($obj in @($range,$pivot,$sheet)) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
        }
        $excel.CalculateFull()
        for ($i=0;$i -lt 8;$i++) {
            $cell=$data.Cells.Item(1,$i+5)
            Write-Output "Lookup $i $($cell.Text)"
            if (!$cell.HasFormula -or $cell.Value2 -ne $expected[$i]) { throw "Date GETPIVOTDATA $i failed" }
        }
        $data.Range('B3').Value2=12.0
        $pivot=$book.Worksheets.Item('Pivot 5').PivotTables(1)
        if (!$pivot.RefreshTable()) { throw 'Date source change failed' }
        $excel.CalculateFull()
        if ($data.Range('I1').Value2 -ne 12) { throw 'Incorrect date group after source change' }
        $data.Range('B3').Value2=3.0
        [void]$pivot.RefreshTable()
        $excel.CalculateFull()
        foreach ($obj in @($pivot,$data,$cell)) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
        Write-Output 'Verified Excel date grouping, GETPIVOTDATA and source refresh'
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

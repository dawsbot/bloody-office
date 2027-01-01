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
        if ($book.RepairMode -or $book.Worksheets.Count -ne 1) { throw "Invalid workbook" }
        $sheet = $book.Worksheets.Item(1)
        if (!$sheet.AutoFilterMode -or !$sheet.FilterMode -or $sheet.AutoFilter.Range.Address() -ne '$B$2:$D$8') { throw "Invalid filter range" }
        if (!$sheet.AutoFilter.Filters.Item(1).On -or $sheet.AutoFilter.Filters.Item(2).On -eq [bool]$edited) { throw "Wrong active columns" }
        $expected = if ($edited) { 37 } else { 19 }
        $hidden = if ($edited) { @(4) } else { @(4,5,6) }
        foreach ($row in 2..8) {
            if ($sheet.Rows.Item($row).Hidden -ne ($hidden -contains $row)) { throw "Row $row visibility mismatch" }
        }
        if ($sheet.Range('F1').Value2 -ne $expected) { throw "Wrong subtotal $($sheet.Range('F1').Value2)" }
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,51) }
        $sheet.AutoFilter.ApplyFilter()
        $excel.CalculateFull()
        if ($sheet.Range('F1').Value2 -ne $expected) { throw "Reapply mismatch" }
        $sheet.ShowAllData()
        $excel.CalculateFull()
        if ($sheet.Range('F1').Value2 -ne 40) { throw "Clear mismatch" }
        Write-Output "Verified filter range, subtotal $expected, hidden rows, reapply and clear"
        $book.Close($false)
        $book = $null
    }
    Write-Output "OUTPUT $([Convert]::ToBase64String([IO.File]::ReadAllBytes($savedFile)))"
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [IO.Directory]::Delete($dir,$true)
}

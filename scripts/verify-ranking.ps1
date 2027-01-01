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
        if (!$sheet.AutoFilterMode -or !$sheet.FilterMode -or $sheet.AutoFilter.Range.Address() -ne '$A$1:$A$12') { throw "Rank filter absent" }
        if ($sheet.AutoFilter.Filters.Item(1).Operator -ne 6) { throw "Expected bottom percent" }
        if ($sheet.Range('C1').Value2 -ne 6 -or $sheet.Range('D1').Value2 -ne 20) { throw "Tie mismatch" }
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,51) }
        $sheet.AutoFilter.ApplyFilter()
        $excel.CalculateFull()
        if ($sheet.Range('D1').Value2 -ne 20) { throw "Rank reapply mismatch" }
        $sheet.ShowAllData()
        $counts = @(1,2,10,11,11,11,11,11,1,2,10,11,11,11,11,11,1,1,1,1,2,5,9,11,1,1,1,1,2,6,9,11)
        $totals = @(11,21,64,65,65,65,65,65,1,3,54,65,65,65,65,65,11,11,11,11,21,45,62,65,1,1,1,1,3,20,44,65)
        $index=0
        foreach ($op in 3,4,5,6) {
            foreach ($n in '1','2','10','15','25','50','90','100') {
                [void]$sheet.Range('A1:A12').AutoFilter(1,$n,$op)
                $excel.CalculateFull()
                if ($sheet.Range('C1').Value2 -ne $counts[$index] -or $sheet.Range('D1').Value2 -ne $totals[$index]) { throw "Unexpected rank $op $n" }
                $sheet.ShowAllData()
                $index++
            }
        }
        Write-Output "Verified 32 ranking filters with ties and percentages"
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

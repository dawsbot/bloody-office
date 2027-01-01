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
        Start-Sleep -Milliseconds 750
        $excel.CalculateFull()
        if ($book.RepairMode) { throw 'Workbook repair' }
        $sheet = $book.Worksheets.Item('Orders')
        $second = $book.Worksheets.Item('Sales West')
        if ($second.Names.Count -ne 1 -or $second.Names.Item(1).Name -notlike '*!Price') { throw 'Local name scope mismatch' }
        if ($sheet.Range('B1').Value2 -ne 12 -or $sheet.Range('C1').Value2 -ne 16 -or $second.Range('B1').Value2 -ne 16) { throw 'Named results mismatch' }
        $second.Range('A1').Value2 = 11.0
        $excel.CalculateFull()
        if ($sheet.Range('C1').Value2 -ne 22 -or $second.Range('B1').Value2 -ne 22 -or $sheet.Range('B1').Value2 -ne 12) { throw 'Name dependencies changed' }
        $second.Range('A1').Value2 = 8.0
        $excel.CalculateFull()
        Write-Output 'Verified local shadowing, qualified references, deletion and recalculation'
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,51) }
        foreach ($obj in @($second,$sheet)) {
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj)
        }
        $book.Close($false)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)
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

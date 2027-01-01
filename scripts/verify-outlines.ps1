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
        $sheet = $book.Worksheets.Item('Plan')
        if ($sheet.Range('A3').EntireRow.OutlineLevel -ne 3 -or $sheet.Range('A2').EntireRow.OutlineLevel -ne 2) { throw 'Row depths' }
        if ($sheet.Range('F1').EntireColumn.Hidden) { throw 'Summary column must remain visible' }
        if ($sheet.Range('C1').EntireColumn.OutlineLevel -ne 2 -or !$sheet.Range('D1').EntireColumn.Hidden) { throw 'Column group' }
        if (!$sheet.Range('A4').EntireRow.Hidden -or $sheet.Range('B10').Value2 -ne 27) { throw 'Collapsed subtotal' }
        $sheet.Outline.ShowLevels(3,2) | Out-Null
        $excel.CalculateFull()
        if ($sheet.Range('A4').EntireRow.Hidden -or $sheet.Range('D1').EntireColumn.Hidden -or $sheet.Range('B10').Value2 -ne 36) { throw 'Expand outline' }
        $sheet.Outline.ShowLevels(2,1) | Out-Null
        $excel.CalculateFull()
        if ($sheet.Range('B10').Value2 -ne 27) { throw 'Collapse again' }
        Write-Output 'Verified row and column levels, visibility, SUBTOTAL, expand and collapse'
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,51) }
        foreach ($obj in @($sheet)) {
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

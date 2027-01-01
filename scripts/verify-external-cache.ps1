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
    # Only for this synthetic Rates.xlsx fixture. Disable link updates.
    foreach ($file in $inputFile,$savedFile) {
        $book=$excel.Workbooks.Open($file,0,$false)
        if ($book.RepairMode -or $book.Worksheets.Count -ne 1) { throw 'Workbook integrity failure' }
        $sheet=$book.Worksheets.Item('Report')
        $excel.CalculateFull()
        $expected=@(9,26,'Venus',$true,$false,99,201,109,0,1,26,0,0,5)
        if ($file -eq $savedFile) { $expected[0] = 8 }
        for ($i=0;$i -lt $expected.Count;$i++) {
            $cell = $sheet.Cells.Item($i+1,1)
            Write-Output "$i $($cell.Text)"
            if ($i -eq 11 -or $i -eq 12) {
                if (!$cell.HasFormula -or $cell.Text -ne '#REF!') { throw "Missing name did not give a reference error" }
                continue
            }
            if (!$cell.HasFormula -or $cell.Value2 -ne $expected[$i]) { throw "External cached result $i" }
        }
        $sheet.Range('B1').Value2 = 3.0
        $excel.CalculateFull()
        if ($sheet.Range('A1').Value2 -ne 8) { throw 'Local change did not recalculate with link cache' }
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,51) }
        $book.Close($false)
        $book = $null
    }
    Write-Output "OUTPUT $([Convert]::ToBase64String([IO.File]::ReadAllBytes($savedFile)))"
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    foreach ($obj in @($cell,$sheet,$excel)) {
        if ($obj) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [IO.Directory]::Delete($dir,$true)
}

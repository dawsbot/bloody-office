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
        if ($book.RepairMode -or $book.Worksheets.Count -ne 1) { throw 'What-if workbook integrity failure' }
        $sheet = $book.Worksheets.Item('Revenue')
        $scenarios = $sheet.Scenarios()
        if ($scenarios.Count -ne 3) { throw 'Scenario count' }
        $cells = @('D7','E8','I7','J8','D11','E12')
        $values = @(6,35,6,19,6,25)
        $formulas = @('=TABLE(C2,D2)','=TABLE(C2,D2)','=TABLE(,D2)','=TABLE(,D2)','=TABLE(C2,)','=TABLE(C2,)')
        for ($j=0;$j -lt $cells.Count;$j++) {
            $cell = $sheet.Range($cells[$j])
            Write-Output "$($cells[$j]) $($cell.Formula) $($cell.Value2)"
            if ($cell.Formula -ne $formulas[$j] -or $cell.Value2 -ne $values[$j]) { throw "Unexpected data table result $($cells[$j])" }
        }
        foreach ($name in 'Peak','Slow','Normal') {
            if ($scenarios.Item($name).ChangingCells.Address() -ne '$C$2:$D$2') { throw "Changing cells moved incorrectly for $name" }
            [void]$scenarios.Item($name).Show()
            $excel.CalculateFull()
            $x = $sheet.Range('C2').Value2
            $y = $sheet.Range('D2').Value2
            $revenue = $sheet.Range('E2').Value2
            Write-Output "Scenario $name revenue $revenue"
            if ($name -eq 'Normal' -and $revenue -ne 6) { throw 'Normal scenario' }
            if ($name -eq 'Slow' -and $revenue -ne 36) { throw 'Slow scenario' }
            if ($name -eq 'Peak' -and $revenue -ne 40) { throw 'Peak scenario' }
            if ($sheet.Range('E8').Value2 -ne 35 -or $sheet.Range('J8').Value2 -ne (7*$x+5) -or $sheet.Range('E12').Value2 -ne (5*$y+10)) {
                throw "Data table did not update for $name"
            }
        }
        $sheet.Range('D6').Value2 = 7.0
        $excel.CalculateFull()
        if ($sheet.Range('D7').Value2 -ne 21) { throw 'Two-variable table did not respond to row change' }
        $sheet.Range('D6').Value2 = 2.0
        $excel.CalculateFull()
        Write-Output 'Verified changing cells and all three TABLE layouts after six row and column edits'
        foreach ($obj in @($cell,$scenarios,$sheet)) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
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

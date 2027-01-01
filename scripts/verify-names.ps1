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
        if ($book.RepairMode -or $book.Worksheets.Count -ne 2) { throw 'Defined names workbook integrity failure' }
        $orders=$book.Worksheets.Item(1)
        $summary=$book.Worksheets.Item(2)
        foreach ($state in 0,1) {
            if ($state -eq 0 -and $file -eq $savedFile) { continue }
            if ($state -eq 1 -and $file -eq $inputFile) {
                $orders.Range('A4').Value2=5.0
                $excel.CalculateFull()
            }
            $want=if ($state -eq 1) { @(24,30,24,10,4,7,'April sales',16,30,48,1,5050,1,820,94,300,90,28,4,72,3) } else { @(19,23.75,19,10,3,7,'April sales',16,23.75,38,1,5050,1,820,79,190,71.25,28,4,57,3) }
            for ($i=0; $i -lt $want.Count; $i++) {
                $cell=$summary.Cells.Item($i+1,1)
                if ($cell.Value2 -ne $want[$i]) { throw "Expected $($want[$i]) in $($cell.Address()) got $($cell.Text) for $($cell.Formula2)" }
            }
            Write-Output "Verified $($want.Count) named formula results, expanded=$state"
        }
        foreach ($obj in @($cell,$summary,$orders)) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,51) }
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

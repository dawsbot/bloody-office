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
        if ($book.RepairMode -or $book.Worksheets.Count -ne 7) { throw 'Wrong sheet count or repaired workbook' }
        $address = if ($edited) { 'B5:G17' } else { 'E3:L14' }
        for ($i=1;$i -le 6;$i++) {
            $sheet = $book.Worksheets.Item($i+1)
            $obj = $sheet.ChartObjects(1)
            $area = $sheet.Range($address)
            foreach ($name in 'Left','Top','Width','Height') {
                if ([Math]::Abs($obj.$name - $area.$name) -gt 1.5) {
                    throw "Chart $i $name differs from $address. Expected $($area.$name), got $($obj.$name)"
                }
            }
            if (($obj.Chart.SeriesCollection(1).Values -join ',') -ne '8,14,9,18') { throw "Values changed in chart $i" }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($area)
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj)
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet)
        }
        Write-Output "Verified six charts' positions and sizes over $address (edited=$edited)"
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

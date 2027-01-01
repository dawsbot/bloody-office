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
        if ($book.RepairMode) { throw 'Unexpected repair' }
        $sheet = $book.Worksheets.Item('Notes')
        if ($sheet.Comments.Count -ne 3) { throw 'Note count mismatch' }
        foreach ($i in 1..3) {
            $cell = $sheet.Range("C$(4+2*$i)")
            $note = $cell.Comment
            if ($cell.Value2 -ne "Row $i" -or $note.Text() -ne "Note $i" -or $note.Author -ne "Author $i") { throw "Note mismatch $i" }
            if ($note.Visible) { throw "Unexpected visible note $i" }
            if ($note.Shape.TopLeftCell.Address() -ne ('$D$' + (4+2*$i))) { throw "Wrong note anchor $i" }
            Write-Output "Verified $($cell.Address()) note $i at $($note.Shape.TopLeftCell.Address())"
        }
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,51) }
        foreach ($obj in @($note,$cell,$sheet)) {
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

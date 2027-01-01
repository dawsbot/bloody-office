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
        if ($book.RepairMode -or $book.Worksheets.Count -ne 2) { throw 'Note workbook repair or missing sheet' }
        $sheet = $book.Worksheets.Item('Notes')
        $second = $book.Worksheets.Item('Review')
        if ($sheet.Comments.Count -ne 2 -or $second.Comments.Count -ne 1) { throw 'Wrong note count' }
        $first = $sheet.Range('A1').Comment
        $blank = $sheet.Range('B2').Comment
        $other = $second.Range('C1').Comment
        if ($first.Author -ne 'Morgan' -or $first.Text().Replace("`r","") -ne "North & South`nCheck < 10") {
            throw 'Edited note text or author mismatch'
        }
        if ($blank.Author -ne 'Sara' -or $blank.Text() -ne 'Blank cell note' -or $null -ne $sheet.Range('B2').Value2) {
            throw 'Note on blank cell mismatch'
        }
        if ($other.Author -ne 'Ana' -or $other.Text() -ne 'Follow up') { throw 'Second sheet note mismatch' }
        if ($first.Visible -or $blank.Visible -or $other.Visible) { throw 'Note unexpectedly visible' }
        if ($null -ne $sheet.Range('B1').Comment -or $sheet.Range('B1').Value2 -ne 42 -or
            !$sheet.Range('B1').HasFormula -or $sheet.Range('A1').Value2 -ne 'Budget') { throw 'Note deletion damaged cell data' }
        Write-Output "Verified $([IO.Path]::GetFileName($file)) legacy notes, authors, text, visibility, deletion and formulas"
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,51) }
        foreach ($obj in @($other,$blank,$first,$second,$sheet)) {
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

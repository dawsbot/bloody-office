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


    $book=$excel.Workbooks.Open($inputFile,0,$false)
    if ($book.RepairMode) { throw 'Excel repaired the Error Checking workbook' }
    $excel.CalculateFull()
    $cases=$book.Worksheets.Item('Cases')
    $errors=0
    foreach ($i in 1..70) {
        $tab,$ref,$expected=([string]$cases.Cells.Item($i,1).Value2).Split("`t")
        if (!$tab -or !$ref) { throw "Missing case $i" }
        $cell=$book.Worksheets.Item($tab).Range($ref)
        $found=0
        foreach ($kind in 1,3,7) {
            if ($cell.Errors.Item($kind).Value) {
                if ($kind -eq 1) { $found+=1 }
                elseif ($kind -eq 3) { $found+=2 }
                else { $found+=4 }
            }
        }
        if ($found -ne [int]$expected) {
            Write-Output "$tab $ref $($cell.Text) expected $expected got $found"
            $errors++
        }
    }
    if ($errors) { throw "$errors incorrect Error Checking results" }
    $sheet=$book.Worksheets.Item('Ignored')
    foreach ($pair in 'A1,1','A4,1','B1,3','B3,3','B4,3','B5,3','A6,7') {
        $ref,$kind=$pair.Split(',')
        if (!$sheet.Range($ref).Errors.Item([int]$kind).Ignore) { throw "$ref failed to ignore $kind" }
    }
    $sheet.Range('A7').Errors.Item(1).Ignore=$true
    $sheet.Range('B2').Errors.Item(3).Ignore=$true
    $sheet.Range('A1').Errors.Item(1).Ignore=$false
    Write-Output 'Verified 70 Error Checking cells, 7 ignored warnings and 3 edits'
    $book.SaveAs($savedFile,51)
    $book.Close($false)
    $book=$null
    Write-Output "OUTPUT $([Convert]::ToBase64String([IO.File]::ReadAllBytes($savedFile)))"
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    foreach ($obj in @($cell,$sheet,$cases,$excel)) {
        if ($obj) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [IO.Directory]::Delete($dir,$true)
}

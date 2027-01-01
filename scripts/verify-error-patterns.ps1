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
    $previous=''
    $errors=0
    foreach ($i in 1..1307) {
        $tab,$ref,$expected=([string]$cases.Cells.Item($i,1).Value2).Split("`t")
        if (!$tab -or !$ref) { throw "Missing case $i" }
        if ($tab -ne $previous) {
            $sheet=$book.Worksheets.Item($tab)
            [void]$sheet.Activate()
            $previous=$tab
        }
        $cell=$sheet.Range($ref)
        $found=0
        if ($cell.Errors.Item(2).Value) { $found+=8 }
        if ($cell.Errors.Item(5).Value) { $found+=16 }
        if ($cell.Errors.Item(4).Value) { $found+=32 }
        if ($cell.Errors.Item(6).Value) { $found+=64 }
        if ($found -ne [int]$expected) {
            Write-Output "$tab $ref $($cell.Formula) expected $expected got $found"
            $errors++
        }
    }
    if ($errors) { throw "$errors incorrect Error Checking results" }
    Write-Output 'Verified 1307 cells for text dates, omissions, inconsistent formulas and unlocked formulas'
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

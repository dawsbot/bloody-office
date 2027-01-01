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
    if ($book.RepairMode) { throw 'Excel repaired the validation worksheet' }
    $sheet=$book.Worksheets.Item('Data')
    $excel.CalculateFull()
    $invalid=@('C1','D1','A2','B2','C2','D2','G2','A3','B3','C3','E3','F3','G3','C4','D4','A5','B5','C5','D5','F5','G5','B6')
    foreach ($cell in $sheet.Range('A1:G6').Cells) {
        $ref=$cell.Address($false,$false)
        if ($cell.Validation.Value -eq ($ref -in $invalid)) { throw "Validation mismatch at $ref" }
    }
    if ($sheet.Shapes.Count -ne 0) { throw 'Circles should not be stored in the file' }
    [void]$sheet.CircleInvalid()
    if ($sheet.Shapes.Count -ne 22) { throw "Invalid circle count $($sheet.Shapes.Count)" }
    $book.SaveAs($savedFile,51)
    [void]$sheet.ClearCircles()
    if ($sheet.Shapes.Count -ne 0) { throw 'ClearCircles failed' }
    $sheet.Range('K1:K500').Validation.Add(1,1,1,'1','5')
    $sheet.Range('K1:K500').Value2=6.0
    [void]$sheet.CircleInvalid()
    if ($sheet.Shapes.Count -ne 255) { throw 'Unexpected maximum circle count' }
    Write-Output 'Verified 42 validation results, 22 invalid data circles, clear and 255-circle limit'
    $book.Close($false)
    $book=$null
    Write-Output "OUTPUT $([Convert]::ToBase64String([IO.File]::ReadAllBytes($savedFile)))"
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    foreach ($obj in @($sheet,$excel)) {
        if ($obj) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [IO.Directory]::Delete($dir,$true)
}

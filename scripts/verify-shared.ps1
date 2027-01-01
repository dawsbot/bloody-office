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
    if ($book.RepairMode -or $book.Worksheets.Count -ne 2) { throw 'Shared workbook integrity failure' }
    $sheet=$book.Worksheets.Item('Forecast')
    if (!$edited) {
        $sheet.Range('A1').Value2=1.0
        $sheet.Range('A2').Value2=2.0
        [void]$sheet.Range('A1:A2').AutoFill($sheet.Range('A1:A200'))
        $sheet.Range('B1').Formula='=$A1*2+$F$1'
        [void]$sheet.Range('B1:B200').FillDown()
        $sheet.Range('C1').Formula="=B1+'Other Data'!" + '$A$1'
        [void]$sheet.Range('C1:C200').FillDown()
        $sheet.Range('D1').Formula='=SUM(A1:C1)'
        [void]$sheet.Range('D1:D200').FillDown()
        $sheet.Range('G1').Formula='=$A1+F$1'
        [void]$sheet.Range('G1:J1').FillRight()
        [void]$sheet.Range('G1:J200').FillDown()
    }
    $excel.CalculateFull()
    $expected = @{B1=7; B100=205; C100=208; D100=513; B200=405; D200=1013; G2=7; J200=208; B10=25; C10=28; D10=63; D2=23; D3=28; H2=8; I2=9; J2=10}
    if ($edited) {
        $expected.B100=227
        $expected.C100=230
        $expected.D100=568
        $expected.B10=777
        $expected.C10=780
        $expected.D10=1567
        $expected.D2=102
        $expected.I2=456
    }
    foreach ($key in $expected.Keys) {
        $cell=$sheet.Range($key)
        $formula=!($edited -and $key -in 'I2','B10')
        if ($cell.Value2 -ne $expected[$key] -or $cell.HasFormula -ne $formula) {
            throw "Unexpected $key $($cell.Formula) $($cell.Text), expected $($expected[$key])"
        }
    }
    Write-Output "Verified $($expected.Count) shared formula results and types (edited=$edited)"
    $book.SaveAs($savedFile,51)
    $book.Close($false)
    $book=$null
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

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
        $book=$excel.Workbooks.Open($file,0,$false)
        if ($book.RepairMode -or $book.Worksheets.Count -ne 4) { throw '3D workbook integrity failure' }
        $sheet=$book.Worksheets.Item('Report')
        $excel.CalculateFull()
        $failed = 0
        for ($i=1;$i -le 199;$i++) {
            $cell = $sheet.Cells.Item($i,1)
            $baseline = [string]$sheet.Cells.Item($i,2).Value2
            if (!$cell.HasFormula -or !$baseline.StartsWith('~')) { throw "Missing formula or baseline at row $i" }
            $expected = $baseline.Substring(1)
            $actual = $cell.Value2
            if ($expected.StartsWith('#')) { $actual = $cell.Text }
            if ($actual -is [double]) {
                $number = [double]::Parse($expected,[Globalization.CultureInfo]::InvariantCulture)
                $match = [Math]::Abs($number-$actual) -lt 1e-9
            } else { $match = [string]$actual -eq $expected }
            if (!$match) {
                Write-Output "Row $i $($cell.Formula2) got $actual expected $expected"
                $failed++
            }
        }
        if ($failed -ne 0) { throw "$failed unexpected 3D results" }
        Write-Output "Verified 199 three-dimensional reference cases in $([IO.Path]::GetFileName($file))"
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

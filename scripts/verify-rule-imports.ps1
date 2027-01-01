$ErrorActionPreference = 'Stop'
# Compares Excel's displayed conditional fills with what Sheets draws for
# between, text contains and a three color scale. Colors are RRGGBB.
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
    $expected = 'A2=112233 A3=112233 A4=112233 B1=112233 B3=112233 D1=FF0000 D2=FFFF00 D3=0000FF '
    foreach ($file in $inputFile,$savedFile) {
        $book = $excel.Workbooks.Open($file,0,$false)
        if ($book.RepairMode) { throw 'Excel repaired the conditional format workbook' }
        $sheet = $book.Worksheets.Item(1)
        $seen = ''
        foreach ($col in 'A','B','D') {
            $last = if ($col -eq 'D') { 3 } else { 5 }
            for ($r = 1; $r -le $last; $r++) {
                $cell = $sheet.Range("$col$r")
                $fill = $cell.DisplayFormat.Interior
                if ($fill.ColorIndex -ne -4142) {
                    $bgr = [int]$fill.Color
                    $rgb = '{0:X2}{1:X2}{2:X2}' -f ($bgr -band 255),(($bgr -shr 8) -band 255),(($bgr -shr 16) -band 255)
                    $seen += "$col$r=$rgb "
                }
            }
        }
        Write-Output "Displayed $seen"
        if ($seen -ne $expected) { throw "Expected $expected" }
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

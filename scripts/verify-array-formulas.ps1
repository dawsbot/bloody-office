$ErrorActionPreference = 'Stop'
# Opens the workbook the "Excel legacy array formulas round trip" test
# writes: A1:A3 holds 1, 2 and 3, and four legacy (Ctrl+Shift+Enter) array
# formulas Sheets entered, saved as <f t="array" ref="..."> on each anchor
# with cached values in every cell: C1:D3 {=A1:A3*{1,10}}, F1:F4 {=A1:A3*2}
# (F4 past the result is #N/A), H1:I2 {=SUM(A1:A3)} (a scalar in every cell)
# and the one-cell K1 {=SUM(A1:A3*A1:A3)}. For each cell the script reads
# HasArray, CurrentArray.Address and FormulaArray, recalculates and compares
# the values with Sheets', then saves a copy for Sheets to read back. It
# starts its own Excel with New-Object and quits only that instance. Not yet
# run.
$dir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
[void][IO.Directory]::CreateDirectory($dir)
$inputFile = Join-Path $dir 'input.xlsx'
$savedFile = Join-Path $dir 'saved.xlsx'
$excel = $null
$book = $null
$na = -2146826246
$cells = @(
    @('A1',$false,'','',1),
    @('C1',$true,'$C$1:$D$3','=A1:A3*{1,10}',1), @('D1',$true,'$C$1:$D$3','=A1:A3*{1,10}',10),
    @('C3',$true,'$C$1:$D$3','=A1:A3*{1,10}',3), @('D3',$true,'$C$1:$D$3','=A1:A3*{1,10}',30),
    @('F1',$true,'$F$1:$F$4','=A1:A3*2',2), @('F3',$true,'$F$1:$F$4','=A1:A3*2',6), @('F4',$true,'$F$1:$F$4','=A1:A3*2',$na),
    @('H1',$true,'$H$1:$I$2','=SUM(A1:A3)',6), @('I2',$true,'$H$1:$I$2','=SUM(A1:A3)',6),
    @('K1',$true,'$K$1','=SUM(A1:A3*A1:A3)',14)
)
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
        if ($book.RepairMode) { throw 'Excel repaired the array formula workbook' }
        $sheet = $book.Worksheets.Item(1)
        $excel.CalculateFull()
        foreach ($c in $cells) {
            $cell = $sheet.Range($c[0])
            $has = [bool]$cell.HasArray
            if ($has -ne $c[1]) { throw "$($c[0]) HasArray is $has, Sheets $($c[1])" }
            if ($has) {
                $address = $cell.CurrentArray.Address()
                $formula = [string]$cell.FormulaArray
                Write-Output "$($c[0]) array $address $formula"
                if ($address -ne $c[2]) { throw "$($c[0]) CurrentArray is $address, Sheets $($c[2])" }
                if ($formula -ne $c[3]) { throw "$($c[0]) FormulaArray is $formula, Sheets $($c[3])" }
            }
            $value = $cell.Value2
            Write-Output "$($c[0]) value $value"
            if ($value -ne $c[4]) { throw "Excel shows $value in $($c[0]), Sheets $($c[4])" }
        }
        # Excel refuses to change part of an array, as Sheets does.
        $refused = $false
        try { $sheet.Range('D2').Value2 = 5 } catch { $refused = $true }
        $d2 = $sheet.Range('D2')
        Write-Output "After setting D2: error $refused, HasArray $($d2.HasArray), value $($d2.Value2)"
        # With DisplayAlerts off, Excel ignores the write without raising an error.
        if (-not $refused -and ($d2.Value2 -ne 20 -or -not $d2.HasArray)) { throw 'Excel changed part of an array' }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet)
        Write-Output "Verified $([IO.Path]::GetFileName($file))"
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

$ErrorActionPreference = 'Stop'
# Opens the Sheets-written Excel Binary Workbook, checks that Excel reads
# it without repair, that its values and formulas match and survive a full
# recalculation, then saves it as .xlsb (FileFormat 50) for Sheets to read.
$dir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
[void][IO.Directory]::CreateDirectory($dir)
$inputFile = Join-Path $dir 'input.xlsb'
$savedFile = Join-Path $dir 'saved.xlsb'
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
    $values = [ordered]@{ A1 = 12.5; C2 = 25; D2 = 12.5; G2 = 'big'; H2 = 42; I2 = 512.5; J2 = 3.142; K2 = 'Label!'; N2 = 20; O2 = 50; P2 = 'none'; Q2 = 4; S2 = 30; T2 = 10; V2 = 2; W2 = 30; X2 = '5x' }
    $formulas = [ordered]@{ C2 = '=A1*2'; H2 = "='Other Sheet'!A1+1"; I2 = '=Rate*A1'; G2 = '=IF(A1>10,"big","small")'; Q2 = '=-2^2'; T2 = '=SUM({1,2;3,4})' }

    foreach ($file in $inputFile,$savedFile) {
        $book = $excel.Workbooks.Open($file,0,$false)
        if ($book.RepairMode) { throw "Excel repaired $file" }
        if ($book.FileFormat -ne 50) { throw "Expected an Excel Binary Workbook, got format $($book.FileFormat)" }
        $names = @($book.Worksheets | ForEach-Object { $_.Name }) -join ','
        if ($names -ne 'Data,Other Sheet') { throw "Sheets were $names" }
        $sheet = $book.Worksheets.Item('Data')
        foreach ($pass in 'saved','recalculated') {
            foreach ($key in $values.Keys) {
                $got = $sheet.Range($key).Value2
                $want = $values[$key]
                $ok = if ($want -is [string]) { $got -eq $want } else { [math]::Abs([double]$got - $want) -lt 1e-9 }
                if (-not $ok) { throw "$pass $key was $got, expected $want" }
            }
            if ($sheet.Range('L2').Text -ne '#DIV/0!') { throw "$pass L2 was $($sheet.Range('L2').Text)" }
            $excel.CalculateFull()
        }
        foreach ($key in $formulas.Keys) {
            $got = $sheet.Range($key).Formula
            if ($got -ne $formulas[$key]) { throw "$key formula was $got, expected $($formulas[$key])" }
        }
        if ($sheet.Range('A1').NumberFormat -ne '0.00%') { throw "A1 format was $($sheet.Range('A1').NumberFormat)" }
        if (-not $sheet.Range('B1').Font.Bold) { throw 'B1 lost bold' }
        if (-not $sheet.Range('A6').MergeCells) { throw 'A6:B7 lost its merge' }
        Write-Output "Checked $file"
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,50) }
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

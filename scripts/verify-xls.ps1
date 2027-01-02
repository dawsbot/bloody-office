$ErrorActionPreference = 'Stop'
# Opens the Excel 97-2003 workbook Sheets wrote, checks that Excel needs no
# repair and calculates the same results, then saves it again as .xls for
# Sheets to read back.
$dir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
[void][IO.Directory]::CreateDirectory($dir)
$inputFile = Join-Path $dir 'input.xls'
$savedFile = Join-Path $dir 'saved.xls'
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
    $expected = [ordered]@{
        'Sales!D2' = 18; 'Sales!D5' = 93.75; 'Sales!A6' = 'big order'; 'Sales!B6' = 9
        'Sales!C6' = 4.92; 'Sales!D6' = 0.8; 'Sales!A7' = 3; 'Sales!B7' = 93.75
        'Sales!C7' = 'Pens'; 'Sales!D7' = 45351; 'Sales!A8' = $true; 'Sales!B8' = 8
        'Sales!C8' = 133.25; 'Sales!D8' = 'none'; 'Sales!A9' = '93.75'; 'Sales!B9' = 0.5
        'Sales!C9' = $true; 'Notes!B1' = 22; 'Notes!A2' = "Unicode: caf$([char]0xE9) $([char]0x2211) $([char]0x65E5)$([char]0x672C)"
    }
    foreach ($file in $inputFile,$savedFile) {
        $book = $excel.Workbooks.Open($file,0,$false)
        if ($book.RepairMode) { throw "Excel repaired $file" }
        if ($book.FileFormat -ne 56) { throw "Expected an Excel 97-2003 workbook, got format $($book.FileFormat)" }
        $excel.CalculateFull()
        # Collect every mismatch so one run shows them all.
        $problems = @()
        foreach ($key in $expected.Keys) {
            $parts = $key.Split('!')
            $cell = $book.Worksheets.Item($parts[0]).Range($parts[1])
            $want = $expected[$key]
            $got = $cell.Value2
            $ok = if ($want -is [double] -or $want -is [int]) { [math]::Abs([double]$got - [double]$want) -lt 1e-9 } else { "$got" -eq "$want" }
            if (-not $ok) { $problems += "$key shows '$got', expected '$want' (formula $($cell.Formula))" }
        }
        $sales = $book.Worksheets.Item('Sales')
        if ($sales.Range('D9').Value2 -ne -2146826246) { $problems += 'Sales!D9 lost #N/A' }
        foreach ($f in 'D2','D5','A6','D6','C8','D8') { if (-not $sales.Range($f).HasFormula) { $problems += "Sales!$f lost its formula" } }
        if (-not $sales.Range('A1').Font.Bold) { $problems += 'Sales!A1 lost bold' }
        if (-not $sales.Range('A2').Font.Italic) { $problems += 'Sales!A2 lost italic' }
        if ($sales.Range('D5').NumberFormat -ne '#,##0.00') { $problems += "Sales!D5 format is $($sales.Range('D5').NumberFormat)" }
        if (-not $sales.Range('A11').MergeCells -or $sales.Range('A11').MergeArea.Address(0,0) -ne 'A11:C12') { $problems += 'Sales!A11:C12 lost its merge' }
        if ($sales.Range('D1').Interior.ColorIndex -eq -4142) { $problems += 'Sales!D1 lost its fill' }
        $names = @()
        foreach ($n in $book.Names) { $names += $n.Name }
        foreach ($n in 'TaxRate','Units') { if ($names -notcontains $n) { $problems += "Name $n missing (found $($names -join ', '))" } }
        if ($problems.Count -gt 0) {
            foreach ($p in $problems) { Write-Output "MISMATCH $p" }
            throw "$($problems.Count) mismatches in $file"
        }
        Write-Output "Checked $file"
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,56) }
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

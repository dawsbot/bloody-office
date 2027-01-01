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
        # Allow Excel to finish initializing the window before COM calls.
        Start-Sleep -Milliseconds 750
        $excel.CalculateFull()
        Write-Output "Opened $([IO.Path]::GetFileName($file))"
        if ($book.RepairMode -or $book.Worksheets.Count -ne 2) { throw 'Wrong sheet count or repaired workbook' }
        $sourceSheet = $book.Worksheets.Item('Production')
        $sheet = $book.Worksheets.Item(2)
        $chart = $sheet.ChartObjects(1).Chart
        if ($chart.ChartType -ne 15 -or $chart.SeriesCollection().Count -ne 1) { throw "Unexpected chart type $($chart.ChartType)" }
        $line = $chart.SeriesCollection(1)
        $formula = $line.Formula.Replace('$','').Replace("'","")
        $x = '1,2,3,4'
        $y = '8,14,9,18'
        $sizeRef = 'Chart 1!C2:C5'
        $name = 'Paris'
        $test = 'B2'
        if ($edited) {
            $x = '1,2,3'
            $y = '15,12,17'
            $sizeRef = 'Production!D2:D4'
            $name = 'London'
            $test = 'C2'
            if (!$formula.Contains('Production!C1,')) { throw "Lost linked name $formula" }
        }
        if (!$formula.Contains($sizeRef) -or $line.Name -ne $name -or ($line.XValues -join ',') -ne $x -or ($line.Values -join ',') -ne $y) {
            throw "Unexpected $formula, series $($line.Name), data $($line.XValues) / $($line.Values)"
        }
        if (!$sheet.Range('C2').HasFormula -or $sheet.Range('C2').Value2 -ne 15) { throw 'Size source changed' }
        $original = $sourceSheet.Range($test).Value2
        $sourceSheet.Range($test).Value2 = 88.0
        $excel.CalculateFull()
        if (!(($line.Values -join ",").StartsWith("88,"))) { throw "Linked bubble did not refresh" }
        $sourceSheet.Range($test).Value2 = $original
        $excel.CalculateFull()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($line)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($chart)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sourceSheet)
        Write-Output "Verified bubble chart, X/Y values, size formula and source updates (edited=$edited)"
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,51) }
        $book.Close($false)
        $book = $null
    }
    Write-Output "OUTPUT $([Convert]::ToBase64String([IO.File]::ReadAllBytes($savedFile)))"
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [IO.Directory]::Delete($dir,$true)
}

# Use a separate, unsaved workbook. The SSH runner provides the TSV fixtures in memory.
$ErrorActionPreference = 'Stop'
if (!$fixtures) {
    $fixtures = [ordered]@{}
    foreach ($name in (Get-Content -LiteralPath (Join-Path $PSScriptRoot "../tests/formulas.txt") -Encoding UTF8)) {
        if ((Get-Content -LiteralPath (Join-Path $PSScriptRoot "../tests/native-only.txt") -Encoding UTF8) -contains $name) { continue }
        $fixtures[$name] = Get-Content -LiteralPath (Join-Path $PSScriptRoot "../tests/$name.tsv") -Encoding UTF8
    }
}
$excel = $null
$euroTools = $null
$book = $null
$sheet = $null
$cell = $null
$cells = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    if ($fixtures.Contains('euroconvert')) {
        # EUROCONVERT comes from the Euro Currency Tools add-in. Opening the
        # add-in file loads it into this instance only and leaves its
        # installed state unchanged for other Excel sessions.
        $euroTools = $excel.Workbooks.Open((Join-Path $excel.LibraryPath 'EUROTOOL.XLAM'))
    }
    $book = $excel.Workbooks.Add(-4167)
    $sheet = $book.Worksheets.Item(1)
    $cells = $sheet.Cells
    $cell = $sheet.Range('G1')
    # Errors are read from Text; keep #BLOCKED! and similar from showing as ####.
    $sheet.Columns('G').ColumnWidth = 40
    $cell.Formula2 = '=SUM(SEQUENCE(3))'
    [void]$cell.Calculate()
    if ($cell.Value2 -ne 6) { throw 'Excel Formula2 health check failed' }
    Write-Output "Excel $($excel.Version) build $($excel.Build) passed Formula2 health check"
    $inputs = @(
        @('East','Open',100,2), @('East','Closed',250,3),
        @('West','Open',75,1), @('North','Open',40,4), @('East','Open',60,2)
    )
    for ($i = 0; $i -lt 5; $i++) {
        for ($j = 0; $j -lt 4; $j++) {
            $v = $inputs[$i][$j]
            $cells.Item($i+1,$j+1).Value2 = [string]$v
        }
    }
    $culture = [System.Globalization.CultureInfo]::InvariantCulture
    $bad = 0
    foreach ($name in $fixtures.Keys) {
        if ($name -eq 'independent') {
            for ($i = 0; $i -lt 4; $i++) {
                $key = [double](1+3*$i)
                $cells.Item($i+1,9).Value2 = [string]$key
                $cells.Item($i+1,10).Value2 = [string]($key*10)
                $cells.Item(1,$i+11).Value2 = [string]$key
                $cells.Item(2,$i+11).Value2 = [string]($key*10)
            }
        }
        if ($name -eq 'structured') {
            $tableSheet = $book.Worksheets.Add()
            $tableSheet.Name = 'Sales Data'
            $headings = @('Region','Units','Net sales','Unit #','Tax[USD]',"O'Brien",'@Rate','Flag:ok','#All','Ro,w','A1','Gross.Amount')
            for ($j = 0; $j -lt $headings.Count; $j++) {
                $tableSheet.Cells.Item(1,$j+1).Value2 = $headings[$j]
            }
            for ($i = 1; $i -le 4; $i++) {
                $tableSheet.Cells.Item($i+1,1).Value2 = @('East','West','North','South')[$i-1]
                for ($j = 2; $j -le $headings.Count; $j++) {
                    $tableSheet.Cells.Item($i+1,$j).Value2 = [double](10*$i+$j)
                }
            }
            $orders = $tableSheet.ListObjects.Add(1,$tableSheet.Range('A1:L5'),$null,1)
            $orders.Name = 'Orders'
            $orders.ShowTotals = $true
            $tableSheet.Cells.Item(6,1).Value2 = 'Totals'
            for ($j = 2; $j -le $headings.Count; $j++) {
                $orders.ListColumns.Item($j).TotalsCalculation = 1
            }
        }
        $total = 0
        $matches = 0
        foreach ($line in $fixtures[$name]) {
            if (!$line) { continue }
            $formula, $expected, $excelOnly = $line.Split("`t")
            if ($null -ne $excelOnly) {
                Write-Output "Known difference $formula Sheets $expected Excel $excelOnly"
                $expected = $excelOnly
            }
            try {
                $cell.Formula2 = $formula
                [void]$cell.Calculate()
            } catch {
                $total++
                $bad++
                Write-Output "$name case $total $formula failed $($_.Exception.Message)"
                continue
            }
            $actual = $cell.Value2
            if ($actual -is [int]) { $actual = $cell.Text }
            if ($actual -is [bool]) { $actual = $actual.ToString().ToUpperInvariant() }
            $total++
            $ok = if ($actual -is [double]) {
                $number = 0.0
                [double]::TryParse($expected,[Globalization.NumberStyles]::Float,$culture,[ref]$number) -and
                    [math]::Abs($actual - $number) -lt 1e-9
            } else { [string]$actual -ceq $expected }
            if ($ok) { $matches++ }
            else {
                $bad++
                Write-Output "$name case $total $formula expected $expected got $actual"
            }
        }
        Write-Output "$name.tsv matched $matches of $total"
        if ($name -eq 'structured') {
            $tableSheet.Delete()
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($orders)
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($tableSheet)
        }
        if (!$total) { throw "Empty fixture $name" }
    }
    if ($bad) { throw "$bad Excel compatibility checks failed" }
} finally {
    if ($book) { $book.Close($false) }
    if ($euroTools) { $euroTools.Close($false) }
    if ($excel) { $excel.Quit() }
    foreach ($obj in @($cell,$cells,$sheet,$book,$euroTools,$excel)) {
        if ($obj) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

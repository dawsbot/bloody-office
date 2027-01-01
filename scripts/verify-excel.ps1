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
$book = $null
$sheet = $null
$cell = $null
$cells = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Add(-4167)
    $sheet = $book.Worksheets.Item(1)
    $cells = $sheet.Cells
    $cell = $sheet.Range('G1')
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
        if (!$total) { throw "Empty fixture $name" }
    }
    if ($bad) { throw "$bad Excel compatibility checks failed" }
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    foreach ($obj in @($cell,$cells,$sheet,$book,$excel)) {
        if ($obj) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

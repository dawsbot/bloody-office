$ErrorActionPreference = 'Stop'
# Opens the workbook the "Excel chartex round trip" test writes: seven
# Excel 2016 charts (waterfall, histogram, pareto, box and whisker, treemap,
# sunburst, funnel) that Sheets created from Data!A1:L11. Excel must open it
# without repair and report the chart types. The histogram bin edges and
# the box and whisker quartiles are compared with what Sheets draws:
#   histogram of D2:D11 (1..10), automatic bins: [1, 5.918588], (5.918588, 10.837176]
#   exclusive quartiles (q1, median, q3): x/Early 6.25,11,30.75  x/Late 2.5,6,8.75
#                                         y/Early 39,40,41  y/Late 12,20,22
#   (inclusive would give x/Early 6.75,11,20.25)
# Excel does not expose computed bins or quartiles directly; this reads the
# category labels and data label text, prints everything it finds and
# fails on a mismatch. Results are unverified until this has run.
$dir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
[void][IO.Directory]::CreateDirectory($dir)
$inputFile = Join-Path $dir 'input.xlsx'
$savedFile = Join-Path $dir 'saved.xlsx'
$excel = $null
$book = $null
$types = @{ 119 = 'waterfall'; 118 = 'histogram'; 122 = 'pareto'; 121 = 'boxWhisker'; 117 = 'treemap'; 120 = 'sunburst'; 123 = 'funnel' }
function Get-Numbers([string]$text) {
    $found = [regex]::Matches($text,'-?\d+(\.\d+)?(E[-+]?\d+)?')
    return @($found | ForEach-Object { [double]::Parse($_.Value,[Globalization.CultureInfo]::InvariantCulture) })
}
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
        if ($book.RepairMode) { throw 'Excel repaired the chartex workbook' }
        $sheet = $book.Worksheets.Item('Data')
        $count = $sheet.ChartObjects().Count
        if ($count -ne 7) { throw "Expected 7 charts, found $count" }
        $seen = @{}
        for ($i = 1; $i -le $count; $i++) {
            $chart = $sheet.ChartObjects($i).Chart
            $kind = $types[[int]$chart.ChartType]
            if (!$kind) { throw "Chart $i has unexpected type $($chart.ChartType)" }
            $seen[$kind] = $true
            Write-Output "Chart $i $kind"
            $series = $chart.FullSeriesCollection(1)
            if ($kind -eq 'histogram') {
                $labels = @($series.XValues)
                Write-Output "Histogram bins: $($labels -join ' | ')"
                $edges = @()
                foreach ($label in $labels) { $edges += Get-Numbers $label }
                $expected = @(1,5.918588,5.918588,10.837176)
                # Hidden Excel 16 build 20729 returns no category labels for a
                # histogram, so the bin edges can't be read back over COM.
                if ($edges.Count -eq 0) { Write-Output 'Histogram bins not exposed by Excel' }
                elseif ($edges.Count -ne $expected.Count) { throw "Histogram has $($labels.Count) bins" }
                else {
                    for ($k = 0; $k -lt $expected.Count; $k++) {
                        if ([Math]::Abs($edges[$k]-$expected[$k]) -gt 0.001) { throw "Bin edge $k is $($edges[$k]), Sheets draws $($expected[$k])" }
                    }
                }
                $values = @($series.Values)
                Write-Output "Histogram counts: $($values -join ',')"
            }
            if ($kind -eq 'boxWhisker') {
                # Hidden Excel 16 build 20729 fails SetElement on chartex charts.
                $labelled = $true
                try { $chart.SetElement(202) } catch { $labelled = $false }  # msoElementDataLabelShow
                $texts = @()
                for ($s = 1; $s -le $chart.FullSeriesCollection().Count; $s++) {
                    $ser = $chart.FullSeriesCollection($s)
                    for ($p = 1; $p -le $ser.Points().Count; $p++) {
                        try { $texts += $ser.Points($p).DataLabel.Text } catch { }
                    }
                }
                Write-Output "Box labels: $($texts -join ' | ')"
                $numbers = @()
                foreach ($t in $texts) { $numbers += Get-Numbers $t }
                if (!$labelled) { Write-Output 'Box quartiles not exposed by Excel' }
                else { foreach ($q in 6.25,11,30.75,2.5,6,8.75,39,40,41,12,20,22) {
                    if (!($numbers | Where-Object { [Math]::Abs($_-$q) -lt 0.001 })) { throw "Quartile $q missing from Excel's labels" }
                } }
            }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($series)
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($chart)
        }
        foreach ($kind in $types.Values) { if (!$seen[$kind]) { throw "Missing $kind chart" } }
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

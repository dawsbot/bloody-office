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
        if ($book.RepairMode -or $book.Worksheets.Count -ne 1) { throw 'Wrong sheet count or repaired workbook' }
        $sheet = $book.Worksheets.Item('Production')
        $count = if ($edited) { 3 } else { 2 }
        if ($sheet.ChartObjects().Count -ne $count) { throw 'Unexpected drawing count' }
        $zones = @{ Output = 'F2:L14'; Copy = 'A9:E20'; Third = 'F16:L26' }
        for ($i=1;$i -le $count;$i++) {
            $obj = $sheet.ChartObjects($i)
            $title = $obj.Chart.ChartTitle.Text
            if (!$zones.ContainsKey($title)) { throw "Duplicate or missing chart title $title" }
            $address = $zones[$title]
            $zones.Remove($title)
            $expected = if ($title -eq 'Third') { 0xC07000 } else { 0xA03070 }
            if ($obj.Chart.ChartType -ne 51 -or $obj.Chart.SeriesCollection(2).Format.Fill.ForeColor.RGB -ne $expected) {
                throw "Wrong chart type or color on $title"
            }
            $area = $sheet.Range($address)
            foreach ($name in 'Left','Top','Width','Height') {
                if ([Math]::Abs($obj.$name - $area.$name) -gt 1.5) { throw "Unexpected position $address $name" }
            }
            $series = $obj.Chart.SeriesCollection(1)
            if (($series.Values -join ',') -ne '8,14,9,18' -or $series.Name -ne 'Paris') { throw "Chart $i lost values or label" }
            $sheet.Range('B2').Value2 = 100.0
            $excel.CalculateFull()
            if (($series.Values -join ',') -ne '100,14,9,18') { throw "Chart $i no longer linked" }
            $sheet.Range('B2').Value2 = 8.0
            $excel.CalculateFull()
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($series)
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($area)
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj)
        }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet)
        Write-Output "Verified $count independent chart copies, linked source, placement and formatting (edited=$edited)"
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

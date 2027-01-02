$ErrorActionPreference = 'Stop'
# Opens the workbook the "Excel filled map round trip" test writes: one
# filled map (chartex layoutId regionMap) that Sheets created from
# Data!A1:B5 (France 10, Germany 20, Japan 30 and Atlantis, which no
# outline matches). Sheets writes the geography with a clear geoCache of
# Natural Earth outlines instead of a Bing binary cache. Excel must open it
# without repair and show one chart. COM may not expose a chart type for
# region maps: the script prints what ChartObjects and Shapes report and
# treats a missing or unknown type as KNOWN rather than a failure. It then
# saves a copy for Sheets to read back. Results are unverified until this
# has run.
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
        if ($book.RepairMode) { throw 'Excel repaired the filled map workbook' }
        $sheet = $book.Worksheets.Item('Data')
        $charts = $sheet.ChartObjects().Count
        $shapes = $sheet.Shapes.Count
        Write-Output "ChartObjects $charts, Shapes $shapes"
        if ($charts -lt 1 -and $shapes -lt 1) { throw 'The filled map is missing' }
        for ($i = 1; $i -le $shapes; $i++) {
            $shape = $sheet.Shapes.Item($i)
            $hasChart = $false
            try { $hasChart = [bool]$shape.HasChart } catch { }
            Write-Output "Shape $i '$($shape.Name)' type $($shape.Type) HasChart $hasChart"
            if ($hasChart) {
                $type = $null
                try { $type = $shape.Chart.ChartType } catch { }
                if ($type -eq 140) { Write-Output "Chart type $type (xlRegionMap)" }
                elseif ($null -eq $type) { Write-Output 'KNOWN: COM exposes no chart type for the filled map' }
                else { Write-Output "KNOWN: COM reports chart type $type for the filled map" }
                try { Write-Output "Title: $($shape.Chart.ChartTitle.Text)" } catch { Write-Output 'KNOWN: COM exposes no title for the filled map' }
            }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($shape)
        }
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

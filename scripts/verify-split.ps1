$ErrorActionPreference = 'Stop'
$dir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
[void][IO.Directory]::CreateDirectory($dir)
$inputFile = Join-Path $dir 'input.xlsx'
$savedFile = Join-Path $dir 'saved.xlsx'
$excel = $null
$book = $null
try {
    [IO.File]::WriteAllBytes($inputFile,[Convert]::FromBase64String($payload))
    # Only this instance is started and quit; other Excel windows stay as they are.
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3
    $excel.EnableEvents = $false
    Write-Output "Excel $($excel.Version) build $($excel.Build)"
    foreach ($file in $inputFile,$savedFile) {
        $book = $excel.Workbooks.Open($file,0,$false)
        Write-Output "Opened $([IO.Path]::GetFileName($file))"
        if ($book.RepairMode) { throw 'Split panes integrity failure' }
        $book.Worksheets.Item('Panes').Activate()
        # The book's first window is ActiveWindow; Excel runs hidden here.
        $window = $book.Windows.Item(1)
        $split = [bool]$window.Split
        $row = [int]$window.SplitRow
        $column = [int]$window.SplitColumn
        $frozen = [bool]$window.FreezePanes
        $panes = [int]$window.Panes.Count
        $zoom = $window.Zoom
        Write-Output "Split $split SplitRow $row SplitColumn $column FreezePanes $frozen Panes $panes Zoom $zoom"
        if (-not $split) { throw 'ActiveWindow.Split is False' }
        if ($frozen) { throw 'ActiveWindow.FreezePanes is True for a split' }
        if ($row -ne 5) { throw "SplitRow $row, expected 5" }
        if ($column -ne 2) { throw "SplitColumn $column, expected 2" }
        if ($panes -ne 4) { throw "Panes.Count $panes, expected 4" }
        if ($zoom -ne 85) { throw "Zoom $zoom, expected 85" }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($window)
        Write-Output 'Verified four split panes and the zoom'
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

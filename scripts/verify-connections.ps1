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
    # Read the connection properties only. Nothing is refreshed.
    $book = $excel.Workbooks.Open($inputFile,0,$false)
    if ($book.RepairMode) { throw 'Workbook integrity failure' }
    $conn = $book.Connections.Item('Query - RegionTotals')
    $ole = $conn.OLEDBConnection
    Write-Output "Description $($conn.Description)"
    Write-Output "RefreshPeriod $($ole.RefreshPeriod) RefreshOnFileOpen $($ole.RefreshOnFileOpen) BackgroundQuery $($ole.BackgroundQuery) SavePassword $($ole.SavePassword)"
    if ($conn.Description -ne 'Totals by region') { throw 'Description' }
    if ($ole.RefreshPeriod -ne 15 -or !$ole.RefreshOnFileOpen -or $ole.BackgroundQuery -or $ole.SavePassword) { throw 'Refresh settings' }
    $table = $book.Worksheets.Item('Summary').ListObjects.Item('RegionTotals')
    $query = $table.QueryTable
    Write-Output "AdjustColumnWidth $($query.AdjustColumnWidth) PreserveFormatting $($query.PreserveFormatting)"
    if ($query.AdjustColumnWidth -or $query.PreserveFormatting) { throw 'Query table options' }
    if ($book.Connections.Item('Query - Managers').OLEDBConnection.RefreshPeriod -ne 0) { throw 'Other connection changed' }
    $book.SaveAs($savedFile,51)
    $book.Close($false)
    $book = $null
    Write-Output "OUTPUT $([Convert]::ToBase64String([IO.File]::ReadAllBytes($savedFile)))"
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    foreach ($obj in @($query,$table,$ole,$conn,$excel)) {
        if ($obj) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [IO.Directory]::Delete($dir,$true)
}

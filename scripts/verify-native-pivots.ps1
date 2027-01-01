$ErrorActionPreference = 'Stop'
# Opens a workbook whose Excel-style PivotTable Sheets refreshed and saved.
# Excel must open it without repair, refresh it from Data!A1:D7 and report
# the same totals as Sheets: East 25, West 85, North 10, Grand Total 120.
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
        if ($book.RepairMode) { throw 'Excel repaired the native pivot workbook' }
        $sheet = $book.Worksheets.Item('Pivot')
        $pivot = $sheet.PivotTables(1)
        if (!$pivot.RefreshTable()) { throw 'Refresh failed' }
        $range = $pivot.TableRange1
        Write-Output "Range $($range.Address().Replace('$',''))"
        $expected = @{ 'East' = 25; 'West' = 85; 'North' = 10; 'Grand Total' = 120 }
        foreach ($key in $expected.Keys) {
            $found = $false
            for ($r = 1; $r -le $range.Rows.Count; $r++) {
                if ($range.Cells.Item($r,1).Text -eq $key) {
                    $found = $true
                    $value = $range.Cells.Item($r,2).Value2
                    if ($value -ne $expected[$key]) { throw "$key returned $value" }
                }
            }
            if (!$found) { throw "Missing item $key" }
        }
        $excel.CalculateFull()
        $data = $book.Worksheets.Item('Data')
        foreach ($pair in @(@('F1',85),@('F2',120),@('F3',10))) {
            $value = $data.Range($pair[0]).Value2
            if ($value -ne $pair[1]) { throw "GETPIVOTDATA $($pair[0]) returned $value" }
        }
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

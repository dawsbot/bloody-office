$ErrorActionPreference = 'Stop'
# Opens tests/power_query/sales.xlsx in Excel, records the cached query
# tables, refreshes every Get & Transform query and fails if Excel's results
# differ from the cached ones Sheets shows. $payload holds the workbook.
$dir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
[void][IO.Directory]::CreateDirectory($dir)
$file = Join-Path $dir 'sales.xlsx'
$excel = $null
$book = $null
function Snapshot($book) {
    $out = @()
    foreach ($name in 'Summary','Report') {
        $used = $book.Worksheets.Item($name).UsedRange
        foreach ($row in 1..$used.Rows.Count) {
            $cells = @()
            foreach ($col in 1..$used.Columns.Count) { $cells += [string]$used.Cells.Item($row,$col).Value2 }
            $out += "$name!$row " + ($cells -join '|')
        }
    }
    $out
}
try {
    [IO.File]::WriteAllBytes($file,[Convert]::FromBase64String($payload))
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3
    Write-Output "Excel $($excel.Version) build $($excel.Build)"
    $book = $excel.Workbooks.Open($file,0,$false)
    if ($book.RepairMode) { throw 'Excel repaired the Power Query workbook' }
    $names = @(); foreach ($q in $book.Queries) { $names += $q.Name }
    Write-Output "Queries: $($names -join ', ')"
    if ($names.Count -ne 3) { throw "Excel read $($names.Count) of 3 queries from the DataMashup part" }
    $before = Snapshot $book
    $book.RefreshAll()
    $excel.CalculateUntilAsyncQueriesDone()
    $after = Snapshot $book
    $bad = 0
    for ($i = 0; $i -lt [Math]::Max($before.Count,$after.Count); $i++) {
        if ($before[$i] -ne $after[$i]) { Write-Output "MISMATCH cached '$($before[$i])' refreshed '$($after[$i])'"; $bad++ }
        else { Write-Output "ok $($after[$i])" }
    }
    if ($bad) { throw "$bad query rows differ after refresh" }
    Write-Output 'Power Query refresh matches the cached tables'
    # Prove the refresh ran: East Pens 12 -> 22 units adds 15 to East revenue.
    $book.Worksheets.Item('Orders').Range('C2').Value2 = 22
    $book.RefreshAll()
    $excel.CalculateUntilAsyncQueriesDone()
    $east = $book.Worksheets.Item('Summary').Range('C2').Value2
    Write-Output "East revenue after edit: $east"
    if ($east -ne 72.5) { throw "Refresh did not pick up the edit (East revenue $east, expected 72.5)" }
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
    [GC]::Collect()
    [IO.Directory]::Delete($dir,$true)
}

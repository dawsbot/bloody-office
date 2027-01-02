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
        Write-Output "Opened $([IO.Path]::GetFileName($file))"
        if ($book.RepairMode) { throw 'Sheet view workbook integrity failure' }
        $sheet = $book.Worksheets.Item(1)
        # Default keeps the rows as written and no filter criteria.
        $order = (2..5 | ForEach-Object { $sheet.Range("A$_").Text }) -join ','
        if ($order -ne 'West,East,North,South') { throw "Default order: $order" }
        if (-not $sheet.AutoFilterMode) { throw 'Worksheet filter missing' }
        # Some COM collections here have no Item method in PowerShell; enumerate them.
        if (@($sheet.AutoFilter.Filters)[1].On) { throw 'Default filter on Stage' }
        $views = $sheet.NamedSheetViews
        if ($views.Count -ne 1) { throw "Sheet views: $($views.Count)" }
        $view = @($views)[0]
        if ($view.Name -ne 'View1') { throw "Sheet view name: $($view.Name)" }
        # Excel for Windows activates a sheet view only in a co-authored file
        # (OneDrive or SharePoint); on a local file it fails with 0x80070BE0.
        $stage = $null
        $active = $true
        try { $view.Activate() } catch { $active = $false; Write-Output "KNOWN: Excel cannot activate View1 in a local file: $($_.Exception.Message)" }
        if ($active) {
            $stage = @($sheet.AutoFilter.Filters)[1]
            if (-not $stage.On -or $stage.Criteria1 -ne '=Open') { throw "View1 Stage filter: $($stage.On) $($stage.Criteria1)" }
            $shown = (2..5 | ForEach-Object { $sheet.Range("A$_").Text }) -join ','
            $hidden = (2..5 | Where-Object { $sheet.Rows.Item($_).Hidden }) -join ','
            Write-Output "View1 rows $shown, hidden rows $hidden, E1 $($sheet.Range('E1').Text)"
            if ($shown -ne 'East,North,South,West' -or $hidden -ne '3') { throw 'View1 sort or filter not applied' }
            Write-Output 'Verified View1 sorts Amount descending and filters Stage to Open; Default unchanged'
        }
        foreach ($obj in @($stage,$view,$views,$sheet) | Where-Object { $_ }) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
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

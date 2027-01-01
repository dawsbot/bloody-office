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
        if ($book.RepairMode -or $book.Worksheets.Count -ne 2) { throw "Invalid workbook" }
        $sheet = $book.Worksheets.Item(1)
        $expected = if ($edited) { "'Daily'!C3" } else { "'East & West'!C3" }
        if ($sheet.Hyperlinks.Count -ne (3-$edited)) { throw "Unexpected link count $($sheet.Hyperlinks.Count)" }
        $first = $sheet.Range('A1').Hyperlinks.Item(1)
        Write-Output "Internal link $($first.SubAddress) tip $($first.ScreenTip)"
        if ($first.SubAddress -ne $expected -or $first.ScreenTip -ne 'Open the report') { throw "Invalid destination" }
        if ($sheet.Range('A2').Value2 -ne 'Documentation') { throw "Lost display text" }
        if (!$edited) {
            $web = $sheet.Range('A2').Hyperlinks.Item(1)
            if ($web.Address -ne 'https://example.invalid/help?a=2&b=3' -or $web.ScreenTip -ne 'Help & tips') { throw "Unexpected HTTPS metadata" }
        } elseif ($sheet.Range('A2').Hyperlinks.Count -ne 0) { throw "Link removal failed" }
        if ($sheet.Range('A3').Formula -ne '=12*3' -or $sheet.Range('A3').Hyperlinks.Item(1).SubAddress -ne 'A1') { throw "Lost formula or internal destination" }
        Write-Output "Verified link metadata, visible text and formulas (edited=$edited)"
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

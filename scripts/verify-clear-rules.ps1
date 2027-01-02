$ErrorActionPreference = 'Stop'
# Opens a workbook where Sheets ran Clear Formats on D5, A4:B4, E1:E3 and
# F1:F2: an x14 data bar (B2:B6) and icon set (A2:A6), and Sheets' own
# greater than 0 (D1:D10), color scale (E1:E10) and =F1>5 (F1:F10) rules.
# Checks each rule's Applies To range and the displayed fills, then saves
# the workbook for Sheets to read back.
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
    $expected = @('1 D1:D4,D6:D10','2 F3:F10','3 E4:E10','4 B2:B3,B5:B6','6 A2:A3,A5:A6')
    foreach ($file in $inputFile,$savedFile) {
        $book = $excel.Workbooks.Open($file,0,$false)
        if ($book.RepairMode) { throw 'Excel repaired the cleared conditional format workbook' }
        $sheet = $book.Worksheets.Item(1)
        $seen = @()
        $all = $sheet.Cells.FormatConditions
        for ($n = 1; $n -le $all.Count; $n++) {
            $fc = $all.Item($n)
            $seen += "$($fc.Type) $($fc.AppliesTo.Address(0,0))"
        }
        $seen = @($seen | Sort-Object)
        Write-Output "Rules $($seen -join '; ')"
        if (($seen -join '; ') -ne ($expected -join '; ')) { throw "Expected $($expected -join '; ')" }
        foreach ($pair in @(@('D5',$false),@('D6',$true),@('F3',$false),@('F5',$false),@('F6',$true),@('E2',$false),@('E4',$true))) {
            $filled = $sheet.Range($pair[0]).DisplayFormat.Interior.ColorIndex -ne -4142
            if ($filled -ne $pair[1]) { throw "$($pair[0]) fill is $filled" }
        }
        Write-Output "Verified the trimmed ranges and fills in $([IO.Path]::GetFileName($file))"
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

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
        Start-Sleep -Milliseconds 750
        $excel.CalculateFull()
        if ($book.RepairMode -or $book.Worksheets.Count -ne 1) { throw 'Font workbook repair or missing sheet' }
        $sheet = $book.Worksheets.Item('Fonts')
        $primary = $sheet.Range('A1')
        if ($primary.Font.Name -ne 'Arial' -or $primary.Font.Size -ne 16 -or !$primary.Font.Bold -or
            !$primary.Font.Italic -or $primary.Font.Underline -ne 2 -or $primary.Font.Color -ne 0x563412 -or
            $primary.Interior.Color -ne 0xCCF2FF) { throw 'Primary font or fill mismatch' }
        $shared = $sheet.Range('B1')
        if ($shared.Font.Name -ne 'Arial' -or $shared.Font.Size -ne 14 -or !$shared.Font.Bold -or
            $shared.Font.Italic -or $shared.Font.Underline -ne -4142 -or $shared.Font.Color -ne 0xA03070 -or
            $shared.Interior.Pattern -ne -4142) { throw 'Independent changes to shared style lost' }
        $mono = $sheet.Range('C1')
        if ($mono.Font.Name -ne 'Courier New' -or $mono.Font.Size -ne 12.5 -or !$mono.Font.Strikethrough -or
            $mono.Interior.Color -ne 0xF7EBDD) { throw 'Courier New, half-point size or strikethrough lost' }
        $heading = $sheet.Range('D1')
        if ($heading.Font.Name -ne 'Times New Roman' -or $heading.Font.Size -ne 20 -or
            $heading.Font.Color -ne 0x0000C0) { throw 'Heading font mismatch' }
        $formula = $sheet.Range('A2')
        if (!$formula.HasFormula -or $formula.Text -ne '42.00' -or $formula.Locked -or
            !$formula.Font.Italic -or $formula.Font.Underline -ne 2 -or $formula.Font.Color -ne 0x008000 -or
            $formula.VerticalAlignment -ne -4160 -or $formula.Borders.Item(9).LineStyle -ne -4119) {
            throw 'Formula, permission or accompanying formats lost'
        }
        $custom = $sheet.Range('B2')
        if ($custom.Interior.Color -ne 0xFFFF00) { throw 'Custom RGB fill mismatch' }
        Write-Output "Verified $([IO.Path]::GetFileName($file)) fonts, sizes, emphasis, colors, shared styles, numeric value, borders and permissions"
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,51) }
        foreach ($obj in @($custom,$formula,$heading,$mono,$shared,$primary,$sheet)) {
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj)
        }
        $book.Close($false)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)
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

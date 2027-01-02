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
        Write-Output "Opened $([IO.Path]::GetFileName($file))"
        if ($book.RepairMode) { throw 'Theme workbook integrity failure' }
        $theme = $book.Theme
        $colors = $theme.ThemeColorScheme
        # msoThemeAccent1 and Accent2 (5, 6); RGB is reported as BGR.
        $accent1 = $colors.Colors(5).RGB
        $accent2 = $colors.Colors(6).RGB
        $dark2 = $colors.Colors(3).RGB
        if ($accent1 -ne 0x26C290 -or $accent2 -ne 0x21A054 -or $dark2 -ne 0x433C2C) { throw "Facet colours: $accent1 $accent2 $dark2" }
        # msoThemeLatin = 1
        $major = $theme.ThemeFontScheme.MajorFont.Item(1).Name
        $minor = $theme.ThemeFontScheme.MinorFont.Item(1).Name
        if ($major -ne 'Trebuchet MS' -or $minor -ne 'Trebuchet MS') { throw "Facet fonts: $major / $minor" }
        $sheet = $book.Worksheets.Item(1)
        $fill = $sheet.Range('A1').Interior
        if ($fill.ThemeColor -ne 5 -or [Math]::Abs($fill.TintAndShade - 0.4) -gt 0.001) { throw "Theme fill: $($fill.ThemeColor) $($fill.TintAndShade)" }
        Write-Output "A1 fill $('{0:X6}' -f [int]$fill.Color) (BGR)"
        Write-Output 'Verified Facet colours and fonts and the theme-bound fill'
        foreach ($obj in @($fill,$sheet,$colors,$theme)) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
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

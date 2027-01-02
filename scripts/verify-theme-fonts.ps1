$ErrorActionPreference = 'Stop'
$dir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
[void][IO.Directory]::CreateDirectory($dir)
$inputFile = Join-Path $dir 'input.xlsx'
$savedFile = Join-Path $dir 'saved.xlsx'
$excel = $null
$book = $null
# xlThemeFontNone, Major and Minor.
$none = 0
$major = 1
$minor = 2
# A1 heading font, A2 Times New Roman, A3 plain, A4 body font, A5 Title style.
function Check-Fonts($sheet, $heading, $body) {
    $expected = @(
        @('A1', $heading, $major),
        @('A2', 'Times New Roman', $none),
        @('A3', $body, $minor),
        @('A4', $body, $minor),
        @('A5', $heading, $major))
    foreach ($row in $expected) {
        $font = $sheet.Range($row[0]).Font
        $name = $font.Name
        $theme = $font.ThemeFont
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($font)
        if ($name -ne $row[1] -or $theme -ne $row[2]) { throw "$($row[0]) font: $name ThemeFont $theme, expected $($row[1]) ThemeFont $($row[2])" }
        Write-Output "$($row[0]) $name ThemeFont $theme"
    }
    $style = $sheet.Range('A5').Style.Name
    if ($style -ne 'Title') { throw "A5 style: $style" }
}
try {
    [IO.File]::WriteAllBytes($inputFile,[Convert]::FromBase64String($payload))
    # Only this Excel is used and quit; never attach to a running one.
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3
    $excel.EnableEvents = $false
    Write-Output "Excel $($excel.Version) build $($excel.Build)"
    $book = $excel.Workbooks.Open($inputFile,0,$false)
    if ($book.RepairMode) { throw 'Theme fonts workbook integrity failure' }
    $sheet = $book.Worksheets.Item(1)
    Check-Fonts $sheet 'Aptos Display' 'Aptos Narrow'
    # Apply the Office 2007 - 2010 theme fonts (msoThemeLatin = 1).
    $scheme = $book.Theme.ThemeFontScheme
    $scheme.MajorFont.Item(1).Name = 'Cambria'
    $scheme.MinorFont.Item(1).Name = 'Calibri'
    Check-Fonts $sheet 'Cambria' 'Calibri'
    Write-Output 'Theme fonts followed the theme; Times New Roman stayed'
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($scheme)
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet)
    $book.SaveAs($savedFile,51)
    $book.Close($false)
    $book = $null
    $book = $excel.Workbooks.Open($savedFile,0,$true)
    $sheet = $book.Worksheets.Item(1)
    Check-Fonts $sheet 'Cambria' 'Calibri'
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet)
    $book.Close($false)
    $book = $null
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

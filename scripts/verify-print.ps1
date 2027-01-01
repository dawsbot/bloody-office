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
        if ($book.RepairMode -or $book.Worksheets.Count -ne 2) { throw 'Print workbook repair or missing sheet' }
        $sheet = $book.Worksheets.Item("O'Brien, Print")
        $budget = $book.Worksheets.Item('Budget')
        $setup = $sheet.PageSetup
        $other = $budget.PageSetup
        if ($setup.PrintArea -ne '$A$1:$D$5' -or $setup.PrintTitleColumns -ne '$A:$B' -or $setup.PrintTitleRows -ne '$1:$2') {
            throw "Wrong print ranges: $($setup.PrintArea) $($setup.PrintTitleColumns) $($setup.PrintTitleRows)"
        }
        if ($setup.Orientation -ne 2 -or $setup.PaperSize -ne 9 -or !$setup.PrintGridlines -or !$setup.PrintHeadings) {
            throw "Page setup mismatch: $($setup.Orientation) $($setup.PaperSize) $($setup.PrintGridlines) $($setup.PrintHeadings)"
        }
        if ([Math]::Abs($setup.LeftMargin - 18) -gt 0.2 -or [Math]::Abs($setup.RightMargin - 18) -gt 0.2 -or
            [Math]::Abs($setup.TopMargin - 36) -gt 0.2 -or [Math]::Abs($setup.BottomMargin - 36) -gt 0.2) {
            throw 'Expected narrow print margins'
        }
        if ($other.PrintArea -ne '$A$1:$B$2' -or $other.Orientation -ne 1 -or $other.PrintTitleRows -or $other.PrintTitleColumns) {
            throw 'Other worksheet page settings lost or overwritten'
        }
        if ($sheet.Range('D5').Value2 -ne 42) { throw 'Formula changed after page setup' }
        Write-Output "Verified $([IO.Path]::GetFileName($file)) print areas, repeating rows and columns, orientation, A4 size, margins, headings and gridlines"
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,51) }
        foreach ($obj in @($setup,$other,$sheet,$budget)) {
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

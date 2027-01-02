$ErrorActionPreference = 'Stop'
# Cell styles and table styles Sheets saved on Sheet1: built-in Good, Heading 1,
# 20% - Accent1 and Currency, the custom cell style Sheets Accent, three tables
# (two built-in table styles and the custom table style Sheets Table). On the
# input copy the runner changes Sheets Accent's fill through Workbook.Styles and
# checks that A2 follows it, then saves; the saved copy keeps the new fill.
$dir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
[void][IO.Directory]::CreateDirectory($dir)
$inputFile = Join-Path $dir 'input.xlsx'
$savedFile = Join-Path $dir 'saved.xlsx'
$excel = $null
$book = $null
$accentFill = 16247773   # RGB(221,235,247)
$changedFill = 10086143  # RGB(255,230,153)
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
        if ($book.RepairMode) { throw 'Excel repaired the styles workbook' }
        $sheet = $book.Worksheets.Item('Sheet1')
        $wantFill = if ($file -eq $inputFile) { $accentFill } else { $changedFill }
        # Cell, style name, BuiltIn, fill (or $null), font colour (or $null), bold (or $null).
        $cells = @(
            @('A1','Good',$true,13561798,24832,$null),
            @('A2','Sheets Accent',$false,$wantFill,7884319,$true),
            @('A3','Heading 1',$true,$null,$null,$true),
            @('A4','20% - Accent1',$true,$null,$null,$null),
            @('A5','Currency',$true,$null,$null,$null)
        )
        foreach ($want in $cells) {
            $cell = $sheet.Range($want[0])
            $style = $cell.Style
            $name = $style.Name
            $builtIn = [bool]$style.BuiltIn
            Write-Output "$($want[0]): style '$name' built-in $builtIn fill $($cell.Interior.Color) font $($cell.Font.Color) bold $($cell.Font.Bold)"
            if ($name -ne $want[1]) { throw "$($want[0]) style '$name', expected '$($want[1])'" }
            if ($builtIn -ne $want[2]) { throw "$($want[0]) style BuiltIn $builtIn, expected $($want[2])" }
            if ($null -ne $want[3] -and $cell.Interior.Color -ne $want[3]) { throw "$($want[0]) Interior.Color $($cell.Interior.Color), expected $($want[3])" }
            if ($null -ne $want[4] -and $cell.Font.Color -ne $want[4]) { throw "$($want[0]) Font.Color $($cell.Font.Color), expected $($want[4])" }
            if ($null -ne $want[5] -and [bool]$cell.Font.Bold -ne $want[5]) { throw "$($want[0]) Font.Bold $($cell.Font.Bold), expected $($want[5])" }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($style)
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($cell)
        }
        Write-Output 'Verified built-in and custom cell styles, their fills, font colours and bold'
        # Table name, range, table style, ShowTotals, ShowTableStyleRowStripes.
        $tables = @(
            @('Table1','$C$1:$D$4','TableStyleLight9',$false,$true),
            @('Table2','$F$1:$G$4','TableStyleMedium2',$true,$false),
            @('Table3','$I$1:$J$3','Sheets Table',$null,$null)
        )
        foreach ($want in $tables) {
            $table = $sheet.ListObjects.Item($want[0])
            $address = $table.Range.Address()
            $styleName = $table.TableStyle.Name
            $totals = [bool]$table.ShowTotals
            $stripes = [bool]$table.ShowTableStyleRowStripes
            Write-Output "$($want[0]) $address style '$styleName' totals $totals row stripes $stripes"
            if ($address -ne $want[1]) { throw "$($want[0]) range $address, expected $($want[1])" }
            if ($styleName -ne $want[2]) { throw "$($want[0]) TableStyle '$styleName', expected '$($want[2])'" }
            if ($null -ne $want[3] -and $totals -ne $want[3]) { throw "$($want[0]) ShowTotals $totals, expected $($want[3])" }
            if ($null -ne $want[4] -and $stripes -ne $want[4]) { throw "$($want[0]) ShowTableStyleRowStripes $stripes, expected $($want[4])" }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($table)
        }
        $custom = $null
        try { $custom = $book.TableStyles.Item('Sheets Table') } catch { throw "Workbook.TableStyles has no 'Sheets Table': $($_.Exception.Message)" }
        if ([bool]$custom.BuiltIn) { throw "Table style 'Sheets Table' reports BuiltIn True" }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($custom)
        Write-Output 'Verified three tables, their table styles, totals and row stripes, and the custom table style'
        if ($file -eq $inputFile) {
            $accent = $book.Styles.Item('Sheets Accent')
            $accent.Interior.Color = $changedFill
            $followed = $sheet.Range('A2').Interior.Color
            Write-Output "Changed Sheets Accent fill to $changedFill; A2 fill now $followed"
            if ($followed -ne $changedFill) { throw "A2 Interior.Color $followed after changing Sheets Accent, expected $changedFill" }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($accent)
            $book.SaveAs($savedFile,51)
        }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet)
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

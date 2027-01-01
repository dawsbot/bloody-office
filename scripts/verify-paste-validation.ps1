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


    $book=$excel.Workbooks.Open($inputFile,0,$false)
    $actual=$book.Worksheets.Item('Target')
    $source=$book.Worksheets.Item('Source')
    $book.SaveAs($savedFile,51)

    # Recreate each operation independently with Excel's xlPasteValidation.
    $sheet=$book.Worksheets.Add()
    $tab=$book.Worksheets.Add()
    $sheet.Range('B3:C4').Validation.Add(7,1,1,'=AND(B3>$A3,C4<$A$1)')
    $sheet.Range('B3:C4').Validation.InputTitle='Check'
    $sheet.Range('B3:C4').Validation.InputMessage='Use a valid amount'
    $sheet.Range('B3:C4').Validation.ErrorTitle='Incorrect'
    $sheet.Range('B3:C4').Validation.ErrorMessage='Outside limits'
    $sheet.Range('D3:D4').Validation.Add(1,2,1,'=$A3','=B$1')
    $sheet.Range('E3:E4').Validation.Add(3,3,1,'East,West')
    $sheet.Range('G3:G4').Validation.Add(3,1,1,'=$A$10:$A$15')
    $sheet.Range('B3:G4').Value2=42.0
    $tab.Range('G5:T11').Validation.Add(2,1,1,'=G4','=12')
    $tab.Range('G5:T11').Value2=9.0
    $tab.Range('G5:T11').NumberFormat='0.000'
    $sheet.Range('B3:G4').Copy()
    $tab.Range('H6:S9').PasteSpecial(6)
    $sheet.Range('C4').Copy()
    $sheet.Range('H6:I7').PasteSpecial(6)
    $sheet.Range('E3').Copy()
    $tab.Range('B2:B4').PasteSpecial(6)
    $sheet.Range('F3').Copy()
    $tab.Range('B3').PasteSpecial(6)
    function Compare-Cells($left,$right,$range) {
        $expected=@{}
        $found=@{}
        foreach ($v in $left.Cells.SpecialCells(-4174).Cells) { $expected[$v.Address()]=$true }
        foreach ($v in $right.Cells.SpecialCells(-4174).Cells) { $found[$v.Address()]=$true }
        foreach ($cell in $left.Range($range).Cells) {
            $ref=$cell.Address()
            $other=$right.Range($ref)
            if ($cell.Value2 -ne $other.Value2 -or $cell.NumberFormat -ne $other.NumberFormat) {
                throw "Changed value or format at $ref"
            }
            $exists=$expected.ContainsKey($ref)
            if ($exists -ne ($found.ContainsKey($ref))) { throw "Validation coverage at $ref" }
            if (!$exists) { continue }
            $a=$cell.Validation
            $b=$other.Validation
            $keys=@('Type','AlertStyle','Formula1','ErrorTitle','ErrorMessage','InputTitle','InputMessage')
            if ($a.Type -in 1,2) { $keys+='Formula2' }
            if ($a.Type -eq 3) { $keys+='InCellDropdown' }
            if ($a.Type -eq 7) { $keys+='ShowInput' }
            foreach ($key in $keys) {
                if ($a.$key -ne $b.$key) { throw "$ref $key expected '$($a.$key)' received '$($b.$key)'" }
            }
        }
    }
    Compare-Cells $tab $actual 'G5:T11'
    Compare-Cells $tab $actual 'B2:B4'
    Compare-Cells $sheet $source 'H6:I7'
    Write-Output 'Verified 105 cells against Excel Paste Special Validation'
    $book.Close($false)
    $book=$null
    Write-Output "OUTPUT $([Convert]::ToBase64String([IO.File]::ReadAllBytes($savedFile)))"
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    foreach ($obj in @($actual,$source,$tab,$sheet,$excel)) {
        if ($obj) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [IO.Directory]::Delete($dir,$true)
}

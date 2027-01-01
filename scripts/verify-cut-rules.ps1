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
    if ($book.RepairMode) { throw 'Excel repaired the Cut workbook' }
    $actual=$book.Worksheets.Item('Rules')
    $source=$book.Worksheets.Item('Oracle')
    $book.SaveAs($savedFile,51)
    [void]$source.Range('C4:D5').Cut($source.Range('G8'))
    $excel.CalculateFull()

    function Read-Rules($sheet) {
        [void]$sheet.Activate()
        $all=@{}
        foreach ($v in $sheet.Cells.SpecialCells(-4174).Cells) { $all[$v.Address()]=$true }
        $results=@{}
        foreach ($range in 'B3:D6','J3:L6','F7:I12','U3:AD6') {
            foreach ($cell in $sheet.Range($range).Cells) {
                $ref=$cell.Address()
                $cell.Select() | Out-Null
                $validation=''
                if ($all.ContainsKey($ref)) {
                    $v=$cell.Validation
                    $validation="$($v.Type)|$($v.Formula1)|$($v.Formula2)|$($v.InputTitle)"
                }
                $cf=$cell.FormatConditions
                $formula=''
                if ($cf.Count -gt 0) {
                    # Unlike Validation.Formula1, a cfRule exposes its formula
                    # at the bounding corner of AppliesTo. Compare the relative
                    # references in R1C1 across separately serialized fragments.
                    $rule=$cf.Item(1)
                    $x=16384
                    $y=1048576
                    foreach ($area in $rule.AppliesTo.Areas) {
                        $x=[math]::Min([int]$x,[int]$area.Column)
                        $y=[math]::Min([int]$y,[int]$area.Row)
                    }
                    $base=$sheet.Cells.Item($y,$x)
                    $formula=$excel.ConvertFormula($rule.Formula1,1,-4150,[Type]::Missing,$base)
                }
                $results[$ref]="$($cell.Value2)|$validation|$($cf.Count)|$formula|$($cell.DisplayFormat.Interior.Color)"
            }
        }
        return $results
    }
    $expected=Read-Rules $source
    $found=Read-Rules $actual
    if ($expected.Count -ne 88 -or $found.Count -ne 88) { throw 'Unexpected coverage' }
    $errors=0
    foreach ($ref in $expected.Keys) {
        if ($found[$ref] -ne $expected[$ref]) {
            Write-Output "$ref expected $($expected[$ref]) found $($found[$ref])"
            $errors++
        }
    }
    if ($errors -gt 0) { throw "$errors cut rule discrepancies" }
    Write-Output 'Verified 88 cells against Excel Cut including validation, conditional formatting and rendered fills'
    $book.Close($false)
    $book=$null
    Write-Output "OUTPUT $([Convert]::ToBase64String([IO.File]::ReadAllBytes($savedFile)))"
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    foreach ($obj in @($actual,$source,$excel)) {
        if ($obj) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [IO.Directory]::Delete($dir,$true)
}

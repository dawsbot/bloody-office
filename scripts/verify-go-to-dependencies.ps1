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
    if ($book.RepairMode) { throw 'Excel repaired the Go To Special worksheet' }
    $sheet=$book.Worksheets.Item('Source')
    $cases=$book.Worksheets.Item('Cases')
    [void]$sheet.Activate()
    $excel.CalculateFull()
    $errors=0
    for ($i=1;$i -le 152;$i++) {
        $spec,$kind,$expected=([string]$cases.Cells.Item($i,1).Value2).Split("`t")
        if (!$spec -or !$expected) { throw "Missing record $i" }
        $inputRange=$sheet.Range($spec)
        [void]$inputRange.Select()
        $result=$null
        try { $result=$inputRange.$kind }
        catch { if ($expected -ne 'none') { Write-Output "$i $spec $kind failed $_" } }
        $found=if ($null -eq $result) { 'none' } else { $result.Address($false,$false) }
        if ($found -eq $expected) { continue }
        if ($expected -ne 'none' -and $null -ne $result) {
            # Compare rectangle coverage without enumerating billions of
            # cells when a formula refers to an entire column.
            $wanted=$sheet.Range($expected)
            $overlap=0L
            foreach ($a in $result.Areas) {
                foreach ($b in $wanted.Areas) {
                    $x=[Math]::Max([int]$a.Column,[int]$b.Column)
                    $y=[Math]::Max([int]$a.Row,[int]$b.Row)
                    $endX=[Math]::Min([int]($a.Column+$a.Columns.Count),[int]($b.Column+$b.Columns.Count))
                    $endY=[Math]::Min([int]($a.Row+$a.Rows.Count),[int]($b.Row+$b.Rows.Count))
                    if ($endX -gt $x -and $endY -gt $y) { $overlap+=[long]($endX-$x)*($endY-$y) }
                }
            }
            if ($overlap -eq $result.CountLarge -and $overlap -eq $wanted.CountLarge) { continue }
        }
        Write-Output "$i $spec $kind expected $expected got $found"
        $errors++
    }
    if ($errors -gt 0) { throw "$errors Go To Special differences" }
    Write-Output 'Verified 152 Excel direct and transitive precedent and dependent selections'
    $book.SaveAs($savedFile,51)
    $book.Close($false)
    $book=$null
    Write-Output "OUTPUT $([Convert]::ToBase64String([IO.File]::ReadAllBytes($savedFile)))"
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    foreach ($obj in @($sheet,$cases,$excel)) {
        if ($obj) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [IO.Directory]::Delete($dir,$true)
}

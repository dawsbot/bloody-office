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
    $sheet=$book.Worksheets.Item('Rules')
    $cases=$book.Worksheets.Item('Cases')
    [void]$sheet.Activate()
    $types=@{ Validation=-4174; SameValidation=-4175; Formats=-4172; SameFormats=-4173 }
    for ($i=1;$i -le 68;$i++) {
        $spec,$kind,$expected=([string]$cases.Cells.Item($i,1).Value2).Split("`t")
        if (!$types.ContainsKey($kind)) { throw "Missing fixture $i" }
        $inputRange=$sheet.Range($spec)
        [void]$inputRange.Select()
        $result=$null
        try { $result=$inputRange.SpecialCells($types[$kind]) } catch {
            if ($expected -ne 'none') { throw "$kind $spec did not select $expected" }
        }
        if ($expected -eq 'none') {
            if ($null -ne $result) { throw "$kind $spec selected an unexpected range" }
            continue
        }
        $remaining=@{}
        foreach ($c in $sheet.Range($expected).Cells) { $remaining[$c.Address()]=$true }
        foreach ($c in $result.Cells) {
            $ref=$c.Address()
            if (!$remaining.ContainsKey($ref)) { throw "$kind $spec unexpectedly selected $ref" }
            $remaining.Remove($ref)
        }
        if ($remaining.Count -ne 0) { throw "$kind $spec omitted cells from $expected" }
    }
    Write-Output 'Verified 68 Excel SpecialCells queries for data validation and conditional formatting'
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

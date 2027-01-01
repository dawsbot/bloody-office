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
    # Recreate the cut on a second workbook so the references can be
    # compared after Excel has calculated both versions independently.
    $control = $excel.Workbooks.Add()
    $sheet = $control.Worksheets.Item(1)
    $sheet.Name = 'Data'
    $dest = $control.Worksheets.Add()
    $dest.Name = 'Target'
    $calc = $control.Worksheets.Add()
    $calc.Name = 'Report'
    $refs = 'A1:C2','A1:B3','A1:C3','A1:C1','A1:A3','B1:D2','A2:B5','A1:C5','A1:B2','A1:B1','A1:A2','A1','A:B','1:2','A:A','1:1','A1:D1'
    for ($i=0;$i -lt 6;$i++) { $sheet.Cells.Item(1+[math]::Floor($i/3),1+$i%3).Value2 = [double]($i+3) }
    for ($i=0;$i -lt $refs.Count;$i++) {
        $calc.Cells.Item(2+$i,1).Formula = "=SUM(Data!$($refs[$i]))"
    }
    [void]$control.Names.Add('NamedSum','=SUM(Data!$A$1:$B$2)')
    [void]$control.Names.Add('DynRange','=OFFSET(Data!$A$1,0,0,2,2)')
    [void]$control.Names.Add('DynIndex','=INDEX(Data!$A$1:$B$2,2,1)')
    [void]$control.Names.Add('SumTerms','=Data!$A$1+Data!$B$1+Data!$C$1')
    [void]$control.Names.Add('PartialArea','=SUM(Data!$A$1:$C$2)')
    [void]$control.Names.Add('TextRef','=INDIRECT("Data!A1")')
    [void]$sheet.Names.Add('LocalSum','=SUM(Data!$A$1:$B$2)')
    [void]$sheet.Range('A1:B2').Cut($dest.Range('D4'))
    foreach ($file in $inputFile,$savedFile) {
        $book = $excel.Workbooks.Open($file,0,$false)
        if ($book.RepairMode) { throw 'Excel repair' }
        $excel.CalculateFull()
        $report = $book.Worksheets.Item('Report')
        for ($i=0;$i -lt $refs.Count;$i++) {
            $a = $report.Cells.Item(2+$i,1)
            $b = $calc.Cells.Item(2+$i,1)
            if ($a.Formula.Replace("'","") -ne $b.Formula -or $a.Value2 -ne $b.Value2) { throw "Cut $($refs[$i]) expected $($b.Formula) got $($a.Formula)" }
        }
        foreach ($name in $control.Names) {
            $actual = $book.Names.Item($name.Name)
            if ($actual.RefersTo.Replace("'","") -ne $name.RefersTo) { throw "Name $($name.Name) expected $($name.RefersTo) got $($actual.RefersTo)" }
        }
        $expected = 20,20,6,12,13,0
        for ($i=0;$i -lt 6;$i++) {
            if ($report.Cells.Item(1,1+$i).Value2 -ne $expected[$i]) { throw "Name result mismatch $i" }
        }
        Write-Output "Verified 17 cut references, seven local and global names and six calculated results"
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,51) }
        $book.Close($false)
        $book = $null
    }
    Write-Output "OUTPUT $([Convert]::ToBase64String([IO.File]::ReadAllBytes($savedFile)))"
} finally {
    if ($book) { $book.Close($false) }
    if ($control) { $control.Close($false) }
    if ($excel) {
        $excel.Quit()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [IO.Directory]::Delete($dir,$true)
}

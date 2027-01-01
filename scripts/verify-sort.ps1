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
        $excel.CalculateFull()
        Write-Output "Opened $([IO.Path]::GetFileName($file))"
        if ($book.RepairMode -or $book.Worksheets.Count -ne 9) { throw "Invalid workbook" }
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,51) }
        $original = $book.Worksheets.Item(1)
        for ($i=0;$i -lt 8;$i++) {
            $sorted = $book.Worksheets.Item($i+2)
            $sort = $original.Sort
            $sort.SortFields.Clear()
            foreach ($j in 0,1,2) {
                $col = 'ABC'[$j]
                $order = 1 + (($i -shr $j) -band 1)
                [void]$sort.SortFields.Add($original.Range("${col}2:${col}7"),0,$order)
            }
            $sort.SetRange($original.Range('A1:D7'))
            $sort.Header = 1
            $sort.Apply()
            $excel.CalculateFull()
            foreach ($row in 1..7) {
                foreach ($col in 1..4) {
                    $actual = $sorted.Cells.Item($row,$col).Formula
                    $expected = $original.Cells.Item($row,$col).Formula
                    if ($actual -cne $expected) { throw "Sort $i row $row col $col got $actual expected $expected" }
                }
            }
        }
        Write-Output 'Verified eight three-key sorts including formula translation'
        $book.Close($false)
        $book = $null
    }
    Write-Output "OUTPUT $([Convert]::ToBase64String([IO.File]::ReadAllBytes($savedFile)))"
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [IO.Directory]::Delete($dir,$true)
}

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
        if ($book.RepairMode -or $book.Worksheets.Count -ne 5) { throw 'Moved workbook integrity failure' }
        $titles=@('April','Report','Feb','Mar','Jan')
        for ($i=0;$i -lt 5;$i++) {
            if ($book.Worksheets.Item($i+1).Name -ne $titles[$i]) { throw "Wrong sheet at index $i" }
        }
        if ($book.ActiveSheet.Name -ne 'April') { throw 'Active sheet changed' }
        if ($book.Worksheets.Item('April').Range('D1').Value2 -ne 10 -or $book.Worksheets.Item('Jan').Range('D1').Value2 -ne 1) { throw 'Local name scope changed' }
        $sheet=$book.Worksheets.Item('Report')
        $expected=@(11,4,1,11,1,13)
        for ($i=0;$i -lt 6;$i++) {
            $cell=$sheet.Cells.Item(1,$i+1)
            if (!$cell.HasFormula -or $cell.Value2 -ne $expected[$i]) { throw "Unexpected $($cell.Formula) $($cell.Text)" }
        }
        Write-Output 'Verified moved worksheet order, active tab, scoped names and 3D references'
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,51) }
        else {
            # Reproduce the independent move cases in memory. Discard all
            # changes so the returned file is the unmodified Excel save.
            $missing=[Type]::Missing
            $book.Worksheets.Item('April').Name='Apr'
            $book.Worksheets.Item('Apr').Move($missing,$book.Worksheets.Item('Mar'))
            $book.Worksheets.Item('Jan').Move($missing,$sheet)
            $spans=@('Jan:Feb','Jan:Mar','Jan:Apr','Feb:Mar','Mar:Apr','Feb:Apr','Jan:Jan','Mar:Jan')
            for ($row=10;$row -le 21;$row++) {
                $fields=([string]$sheet.Cells.Item($row,1).Value2).Split(' ')
                $from=[int]$fields[0]
                $to=[int]$fields[1]
                for ($i=0;$i -lt 8;$i++) { $sheet.Cells.Item($i+1,9).Formula="=SUM($($spans[$i])!A1)" }
                $tab=$book.Worksheets.Item($from+1)
                $target=$book.Worksheets.Item($to+1)
                $previous=$book.Worksheets.Item($from)
                if ($from -lt $to) { $tab.Move($missing,$target) } else { $tab.Move($target) }
                for ($i=0;$i -lt 8;$i++) {
                    $formula=$sheet.Cells.Item($i+1,9).Formula
                    if ($formula -ne "=SUM($($fields[$i+2])!A1)") { throw "Unexpected $formula after moving $from to $to" }
                }
                $tab.Move($missing,$previous)
            }
            Write-Output 'Verified 96 native Excel move comparisons'
        }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet)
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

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
        if ($book.RepairMode) { throw 'Unexpected Excel repair' }
        $sheet = $book.Worksheets.Item('Source')
        $target = $book.Worksheets.Item('Target')
        if ($target.Comments.Count -ne 5 -or $target.Hyperlinks.Count -ne 5) { throw 'Missing copied annotations' }
        if ($sheet.Comments.Count -ne 6 -or $sheet.Hyperlinks.Count -ne 4) { throw 'Source annotation counts changed' }
        foreach ($address in 'B4','F1','H1','F2','H2') {
            $cell = $target.Range($address)
            if ($cell.Value2 -ne 'Apple' -or $cell.Comment.Text() -ne 'First' -or $cell.Comment.Author -ne 'Sara') { throw "Note mismatch at $address" }
            $link = $cell.Hyperlinks.Item(1)
            if ($link.SubAddress -ne 'Source!A2' -or $link.ScreenTip -ne 'Apple tooltip') { throw "Link mismatch at $address" }
        }
        # Exercise the matching native Excel command on a separate scratch sheet.
        $control = $book.Worksheets.Add()
        $control.Range('A1').Value2 = 'Apple'
        $control.Range('B1').Value2 = 'Pear'
        [void]$control.Range('A1').AddComment('First')
        [void]$control.Hyperlinks.Add($control.Range('A1'),'','Source!A2','Apple tooltip')
        $i = 0
        foreach ($mode in -4144,-4104,-4163,-4123) {
            $i++
            $control.Range("D${i}:E$i").Value2 = 'Original'
            [void]$control.Range("D$i").AddComment('Target1')
            [void]$control.Range("E$i").AddComment('Target2')
            [void]$control.Hyperlinks.Add($control.Range("E$i"),'','Source!G3','Old')
            [void]$control.Range('A1:B1').Copy()
            [void]$control.Range("D$i").PasteSpecial($mode)
            foreach ($address in "D$i","E$i") {
                $a = $sheet.Range($address)
                $b = $control.Range($address)
                if ($a.Value2 -ne $b.Value2 -or $a.Hyperlinks.Count -ne $b.Hyperlinks.Count) { throw "Paste mismatch at $address" }
                if (($null -eq $a.Comment) -ne ($null -eq $b.Comment)) { throw "Comment mismatch at $address" }
                if ($a.Comment -and $a.Comment.Text() -ne $b.Comment.Text()) { throw "Text mismatch at $address" }
            }
        }
        [void]$control.Delete()
        Write-Output 'Verified notes, values, formulas and normal paste against native Excel'
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,51) }
        foreach ($obj in @($control,$target,$sheet)) {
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

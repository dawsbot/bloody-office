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
        Write-Output "Opened $([IO.Path]::GetFileName($file))"
        if ($book.RepairMode) { throw 'Workbook protection integrity failure' }
        if (-not $book.ProtectStructure) { throw 'Structure is not protected' }
        $refused = $false
        try { [void]$book.Worksheets.Add() } catch { $refused = $true }
        if (-not $refused -or $book.Worksheets.Count -ne 2) { throw 'A sheet was added to the protected structure' }
        $wrong = $false
        try { $book.Unprotect('S3cret') } catch { $wrong = $true }
        if (-not $wrong -or -not $book.ProtectStructure) { throw 'A wrong password unprotected the workbook' }
        $book.Unprotect('s3cret')
        if ($book.ProtectStructure) { throw 'The password did not unprotect the workbook' }
        Write-Output "Verified the structure lock, the wrong password and s3cret; D2 $($book.Worksheets.Item(1).Range('D2').Text)"
        $book.Protect('s3cret',$true,$false)
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,51) }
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

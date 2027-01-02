# Run by verify-ods.sh with $mode ('libreoffice' or 'excel') and $payload
# (the Sheets-written .ods, base64). Prints OUTPUT <name> <base64> lines.
$ErrorActionPreference = 'Stop'
$dir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
[void][IO.Directory]::CreateDirectory($dir)
$inputFile = Join-Path $dir 'input.ods'
$excel = $null
$book = $null

function Send-File($path,$name) {
    if (!(Test-Path $path)) { throw "Missing $name" }
    Write-Output "OUTPUT $name $([Convert]::ToBase64String([IO.File]::ReadAllBytes($path)))"
}

function Convert-Office($soffice,$installation,$format,$outDir,$source) {
    $arguments = @("-env:UserInstallation=$installation",'--headless','--norestore','--nologo','--convert-to',$format,'--outdir',"`"$outDir`"","`"$source`"")
    $target = Join-Path $outDir ([IO.Path]::GetFileNameWithoutExtension($source) + ".$format")
    $process = Start-Process -FilePath $soffice -ArgumentList $arguments -NoNewWindow -PassThru
    # Reading Handle keeps the exit code available after the process ends.
    [void]$process.Handle
    if (!$process.WaitForExit(180000)) {
        throw "LibreOffice did not finish converting $([IO.Path]::GetFileName($source)) to $format"
    }
    $process.WaitForExit()
    # The output file is the success condition. soffice.exe can hand the
    # work to soffice.bin, so a nonzero or missing code alone proves nothing.
    if (!(Test-Path $target) -or (Get-Item $target).Length -eq 0) {
        throw "LibreOffice wrote no $format file (exit code $($process.ExitCode))"
    }
    $target
}

function Test-Value($cell,$expected) {
    $value = $cell.Value2
    if ($expected -is [double]) { return ($value -is [double]) -and [math]::Abs($value-$expected) -lt 1e-9 }
    return $value -eq $expected
}

try {
    [IO.File]::WriteAllBytes($inputFile,[Convert]::FromBase64String($payload))
    if ($mode -eq 'libreoffice') {
        # soffice.com is the console launcher, which waits for the conversion.
        $soffice = @("$env:ProgramFiles\LibreOffice\program\soffice.com","$env:ProgramFiles\LibreOffice\program\soffice.exe",
            "${env:ProgramFiles(x86)}\LibreOffice\program\soffice.com","${env:ProgramFiles(x86)}\LibreOffice\program\soffice.exe") |
            Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
        if (!$soffice) {
            $command = Get-Command soffice.exe -ErrorAction SilentlyContinue
            if ($command) { $soffice = $command.Source }
        }
        if (!$soffice) { throw 'LibreOffice soffice.exe was not found' }
        Write-Output "LibreOffice at $soffice"
        # A private profile keeps this run apart from any open LibreOffice window.
        $installation = 'file:///' + ((Join-Path $dir 'profile') -replace '\\','/')
        $xlsx = Convert-Office $soffice $installation 'xlsx' (Join-Path $dir 'xlsx') $inputFile
        Write-Output 'LibreOffice converted the .ods to .xlsx'
        $ods = Convert-Office $soffice $installation 'ods' (Join-Path $dir 'ods') $xlsx
        Write-Output 'LibreOffice converted that .xlsx back to .ods'
        Send-File $xlsx 'saved-libreoffice.xlsx'
        Send-File $ods 'saved-libreoffice.ods'
    } elseif ($mode -eq 'excel') {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $excel.AutomationSecurity = 3
        $excel.EnableEvents = $false
        Write-Output "Excel $($excel.Version) build $($excel.Build)"
        $book = $excel.Workbooks.Open($inputFile,0,$true)
        $excel.CalculateFull()
        if ($book.Worksheets.Count -ne 3) { throw "Expected 3 sheets, found $($book.Worksheets.Count)" }
        $data = $book.Worksheets.Item('Data')
        $summary = $book.Worksheets.Item('Summary')
        $expected = [ordered]@{
            A1 = 10.25; A2 = 20.0; A3 = 'big'; A4 = 1.25; A5 = 3.42; A6 = 10.0; A7 = 2.0; A8 = 'n=3'
            A9 = $true; A10 = 4.0; A11 = 10.25; A12 = 200.0; A13 = 'div'; A14 = 0.0; A15 = 10.0
        }
        foreach ($key in $expected.Keys) {
            $cell = $summary.Range($key)
            if (!$cell.HasFormula) { throw "Summary!$key lost its formula" }
            if (!(Test-Value $cell $expected[$key])) { throw "Summary!$key $($cell.Formula) gave $($cell.Text)" }
        }
        Write-Output "Verified $($expected.Count) Summary formulas and values"
        $formulas = [ordered]@{ A1 = '=Data!D5'; A4 = '=AVERAGE(Prices)'; A6 = '=SUM({1,2;3,4})'; A12 = "='Q1 Sales'!A1*2" }
        foreach ($key in $formulas.Keys) {
            $text = $summary.Range($key).Formula
            if ($text -ne $formulas[$key]) { throw "Summary!$key formula was $text" }
        }
        if (!(Test-Value $data.Range('D5') 10.25) -or $data.Range('D5').Formula -ne '=SUM(D2:D4)') { throw 'Data!D5 total changed' }
        if (!$data.Range('A7').MergeCells -or $data.Range('A7').MergeArea.Address($false,$false) -ne 'A7:C7') { throw 'Merged cells changed' }
        if (!$data.Range('A1').Font.Bold -or !$data.Range('A5').Font.Italic) { throw 'Bold or italic changed' }
        if ($data.Range('A1').Interior.Color -ne 0x00ffff) { throw "A1 fill was $($data.Range('A1').Interior.Color)" }
        # Hidden Excel shows ### in narrow columns, so widen them before reading Text.
        $data.Columns.Item(5).ColumnWidth = 40
        $data.Columns.Item(6).ColumnWidth = 40
        if ($data.Range('F2').NumberFormat -ne 'yyyy-mm-dd' -or $data.Range('F2').Value2 -ne 45306 -or $data.Range('F2').Text -ne '2024-01-15') {
            throw "Date format $($data.Range('F2').NumberFormat) gave $($data.Range('F2').Text)"
        }
        # E2 is 3.75/10.25.
        if ($data.Range('E2').NumberFormat -ne '0.0%' -or !(Test-Value $data.Range('E2') (3.75/10.25)) -or $data.Range('E2').Text -ne '36.6%') {
            throw "Percent format $($data.Range('E2').NumberFormat) gave $($data.Range('E2').Text)"
        }
        if ($data.Range('A9').Text -ne '0042') { throw "Leading-zero text changed: A9 shows $($data.Range('A9').Text)" }
        Write-Output 'Verified merges, bold, italic, fill and number formats'
        $saved = Join-Path $dir 'saved-excel.ods'
        $book.SaveAs($saved,60)
        $book.Close($false)
        $book = $null
        Send-File $saved 'saved-excel.ods'
    } else { throw "Unknown mode $mode" }
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) {
        $excel.Quit()
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    Remove-Item $dir -Recurse -Force -ErrorAction SilentlyContinue
}

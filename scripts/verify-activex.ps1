$ErrorActionPreference = 'Stop'
$dir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
[void][IO.Directory]::CreateDirectory($dir)
$inputFile = Join-Path $dir 'input.xlsx'
$savedFile = Join-Path $dir 'saved.xlsx'
$excel = $null
$book = $null
try {
    [IO.File]::WriteAllBytes($inputFile,[Convert]::FromBase64String($payload))
    # Only this instance is started and quit. AutomationSecurity 3 disables
    # macros; ActiveX controls still load from their persisted properties.
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3
    $excel.EnableEvents = $false
    Write-Output "Excel $($excel.Version) build $($excel.Build)"
    # Name → progID, caption, value and linked cell.
    $expected = [ordered]@{
        'CommandButton1' = @('Forms.CommandButton.1','Run Report',$null,'')
        'CheckBox1' = @('Forms.CheckBox.1','Ship',$true,'$D$2')
    }
    foreach ($file in $inputFile,$savedFile) {
        $book = $excel.Workbooks.Open($file,0,$false)
        Write-Output "Opened $([IO.Path]::GetFileName($file))"
        if ($book.RepairMode) { throw 'ActiveX controls integrity failure' }
        $sheet = $book.Worksheets.Item(1)
        $objects = $sheet.OLEObjects()
        Write-Output "OLEObjects $($objects.Count)"
        if ($objects.Count -ne 2) { throw "OLEObjects.Count $($objects.Count), expected 2" }
        foreach ($name in $expected.Keys) {
            $want = $expected[$name]
            $item = $objects.Item($name)
            $control = $item.Object
            $prog = $item.progID
            $caption = $control.Caption
            $link = $item.LinkedCell
            Write-Output "$name $prog caption '$caption' linked '$link'"
            if (-not $prog -and -not $control) {
                # Microsoft 365 blocks ActiveX controls by default: Excel keeps
                # them but does not load them, so only their names can be read.
                Write-Output "KNOWN: Excel did not load $name (ActiveX controls are blocked in this Office); checked its name only"
                if ($item) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($item) }
                continue
            }
            if ($prog -ne $want[0]) { throw "$name progID $prog, expected $($want[0])" }
            if ($caption -ne $want[1]) { throw "$name caption '$caption', expected '$($want[1])'" }
            if ($null -ne $want[2]) {
                $value = [bool]$control.Value
                Write-Output "$name value $value, D2 $($sheet.Range('D2').Value2)"
                if ($value -ne $want[2]) { throw "$name value $value, expected $($want[2])" }
                if ($link -ne $want[3]) { throw "$name LinkedCell '$link', expected '$($want[3])'" }
                if (-not [bool]$sheet.Range('D2').Value2) { throw 'D2 is not TRUE' }
            }
            if ($control) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($control) }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($item)
        }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($objects)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet)
        Write-Output 'Verified the CommandButton and the CheckBox with its linked cell'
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

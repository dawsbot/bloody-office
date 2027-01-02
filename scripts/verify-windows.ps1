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
    # Window number → active sheet, Visible and Zoom.
    $expected = @{ 1 = @('Budget',$true,100); 2 = @('Notes',$true,150); 3 = @('Budget',$false,100) }
    foreach ($file in $inputFile,$savedFile) {
        $book = $excel.Workbooks.Open($file,0,$false)
        Write-Output "Opened $([IO.Path]::GetFileName($file))"
        if ($book.RepairMode) { throw 'Workbook windows integrity failure' }
        $count = $book.Windows.Count
        Write-Output "Windows $count"
        if ($count -ne 3) { throw "Workbook.Windows.Count $count, expected 3" }
        foreach ($window in @($book.Windows)) {
            $n = [int]$window.WindowNumber
            $want = $expected[$n]
            if (-not $want) { throw "Unexpected window number $n" }
            $sheet = $window.ActiveSheet.Name
            $visible = [bool]$window.Visible
            $zoom = $window.Zoom
            Write-Output "$($window.Caption): $sheet visible $visible zoom $zoom gridlines $($window.DisplayGridlines)"
            if ($sheet -ne $want[0]) { throw "Window $n shows $sheet, expected $($want[0])" }
            if ($visible -ne $want[1]) { throw "Window $n visible $visible, expected $($want[1])" }
            if ($zoom -ne $want[2]) { throw "Window $n zoom $zoom, expected $($want[2])" }
            if ($n -eq 2 -and $window.DisplayGridlines) { throw 'Window 2 shows gridlines' }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($window)
        }
        Write-Output 'Verified three workbook windows, their sheets and visibility'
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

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
    # xlNormalView 1, xlPageBreakPreview 2, xlPageLayoutView 3.
    $expected = @(2,3,1)
    foreach ($file in $inputFile,$savedFile) {
        $book = $excel.Workbooks.Open($file,0,$false)
        Write-Output "Opened $([IO.Path]::GetFileName($file))"
        if ($book.RepairMode) { throw 'Page Break Preview workbook integrity failure' }
        $window = $book.Windows.Item(1)
        for ($i = 1; $i -le 3; $i++) {
            $sheet = $book.Worksheets.Item($i)
            $sheet.Activate()
            $view = $window.View
            Write-Output "$($sheet.Name) view $view"
            if ($view -ne $expected[$i-1]) { throw "$($sheet.Name) view $view, expected $($expected[$i-1])" }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet)
        }
        $plan = $book.Worksheets.Item(1)
        $breaks = $plan.HPageBreaks.Count
        $row = $plan.HPageBreaks.Item(1).Location.Row
        Write-Output "Budget horizontal breaks $breaks, first at row $row"
        if ($row -ne 4) { throw "First manual break at row $row" }
        Write-Output 'Verified Page Break Preview, Page Layout and Normal views per sheet'
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($plan)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($window)
        $book.Worksheets.Item(1).Activate()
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

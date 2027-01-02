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
        if ($book.RepairMode) { throw 'WordArt integrity failure' }
        $sheet = $book.Worksheets.Item(1)
        $count = $sheet.Shapes.Count
        Write-Output "Shapes $count"
        if ($count -ne 2) { throw "Shapes.Count $count, expected 2" }
        # WordArt style 1: black fill with an outer shadow.
        $art = $sheet.Shapes.Item(1)
        $range = $art.TextFrame2.TextRange
        $font = $range.Font
        Write-Output "$($art.Name): '$($range.Text)' fill $($font.Fill.ForeColor.RGB) shadow $($font.Shadow.Visible) glow $($font.Glow.Radius) reflection $($font.Reflection.Type) size $($font.Size) bold $($font.Bold)"
        if ($range.Text -ne 'Quarterly') { throw "WordArt text '$($range.Text)', expected Quarterly" }
        if ($font.Fill.ForeColor.RGB -ne 0) { throw "WordArt fill $($font.Fill.ForeColor.RGB), expected black" }
        if ($font.Shadow.Visible -ne -1) { throw 'WordArt lost its shadow' }
        if ($font.Size -ne 54) { throw "WordArt size $($font.Size), expected 54" }
        # The equation: Pythagorean Theorem in Office Math.
        $eq = $sheet.Shapes.Item(2)
        $text = $eq.TextFrame2.TextRange.Text
        Write-Output "$($eq.Name): '$text'"
        if (-not $text.Contains('=') -or -not $text.Contains('2')) { throw "Equation text '$text' lost its math" }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet)
        Write-Output 'Verified the WordArt text and effects and the equation'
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

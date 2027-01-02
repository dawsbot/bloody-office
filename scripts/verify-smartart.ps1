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
        if ($book.RepairMode) { throw 'SmartArt integrity failure' }
        $sheet = $book.Worksheets.Item(1)
        $count = $sheet.Shapes.Count
        Write-Output "Shapes $count"
        if ($count -ne 2) { throw "Shapes.Count $count, expected 2" }
        # Insert > Icons: an SVG picture with its PNG fallback is msoGraphic (28).
        $icon = $sheet.Shapes.Item(1)
        Write-Output "$($icon.Name): Type $($icon.Type)"
        if ($icon.Type -ne 28) { throw "Icon type $($icon.Type), expected 28 (msoGraphic)" }
        # Insert > SmartArt: Basic Process with three nodes.
        $art = $sheet.Shapes.Item(2)
        Write-Output "$($art.Name): Type $($art.Type) HasSmartArt $($art.HasSmartArt)"
        if ($art.HasSmartArt -ne -1) { throw 'The SmartArt graphic was not read as SmartArt' }
        $layout = $art.SmartArt.Layout.Id
        Write-Output "Layout $layout"
        # Excel reports the layout id with a #N suffix for the layout's variant.
        if ($layout -notmatch '^urn:microsoft\.com/office/officeart/2005/8/layout/process1(#\d+)?$') { throw "Layout $layout, expected process1" }
        $nodes = $art.SmartArt.AllNodes
        $texts = @()
        for ($i = 1; $i -le $nodes.Count; $i++) { $texts += $nodes.Item($i).TextFrame2.TextRange.Text }
        Write-Output "Nodes: $($texts -join ', ')"
        if (($texts -join '|') -ne 'Plan|Build|Ship') { throw "SmartArt nodes '$($texts -join '|')', expected Plan|Build|Ship" }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet)
        Write-Output 'Verified the icon and the SmartArt nodes'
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

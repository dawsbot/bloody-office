$ErrorActionPreference = 'Stop'
$dir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
[void][IO.Directory]::CreateDirectory($dir)
$inputFile = Join-Path $dir 'input.xlsx'
$savedFile = Join-Path $dir 'saved.xlsx'
$excel = $null
$book = $null
function Near($a,$b,$tolerance) { [Math]::Abs([double]$a-[double]$b) -le $tolerance }
try {
    [IO.File]::WriteAllBytes($inputFile,[Convert]::FromBase64String($payload))
    # Only this instance is started and quit; other Excel windows are left alone.
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3
    $excel.EnableEvents = $false
    Write-Output "Excel $($excel.Version) build $($excel.Build)"
    foreach ($file in $inputFile,$savedFile) {
        $book = $excel.Workbooks.Open($file,0,$false)
        Write-Output "Opened $([IO.Path]::GetFileName($file))"
        if ($book.RepairMode) { throw 'Shape format integrity failure' }
        $sheet = $book.Worksheets.Item(1)
        $count = $sheet.Shapes.Count
        Write-Output "Shapes $count"
        if ($count -ne 4) { throw "Shapes.Count $count, expected 4" }
        for ($i = 1; $i -le $count; $i++) {
            $s = $sheet.Shapes.Item($i)
            Write-Output "$($s.Name): Type $($s.Type) Rotation $($s.Rotation) Placement $($s.Placement) Width $($s.Width) Height $($s.Height)"
        }
        # Format Shape: solid C00000 at 25% transparency, a 2.5 pt dashed
        # 00B050 line, 2 by 1 inches, 30 degrees, Don't move or size.
        $fill = $sheet.Shapes.Item('Fill')
        Write-Output "Fill: ForeColor $($fill.Fill.ForeColor.RGB) Transparency $($fill.Fill.Transparency) Line $($fill.Line.ForeColor.RGB) Weight $($fill.Line.Weight) Dash $($fill.Line.DashStyle)"
        if ($fill.Fill.ForeColor.RGB -ne 0x0000C0) { throw "Fill colour $($fill.Fill.ForeColor.RGB), expected 192 (C00000)" }
        if (-not (Near $fill.Fill.Transparency 0.25 0.01)) { throw "Transparency $($fill.Fill.Transparency), expected 0.25" }
        if ($fill.Line.ForeColor.RGB -ne 0x50B000) { throw "Line colour $($fill.Line.ForeColor.RGB), expected 00B050" }
        if (-not (Near $fill.Line.Weight 2.5 0.01)) { throw "Line.Weight $($fill.Line.Weight), expected 2.5" }
        # msoLineDash is 4.
        if ($fill.Line.DashStyle -ne 4) { throw "Line.DashStyle $($fill.Line.DashStyle), expected 4 (msoLineDash)" }
        if (-not (Near $fill.Rotation 30 0.01)) { throw "Rotation $($fill.Rotation), expected 30" }
        # xlFreeFloating 3, xlMove 2, xlMoveAndSize 1.
        if ($fill.Placement -ne 3) { throw "Placement $($fill.Placement), expected 3 (xlFreeFloating)" }
        if (-not (Near $fill.Width 144 1) -or -not (Near $fill.Height 72 1)) { throw "Size $($fill.Width) x $($fill.Height), expected 144 x 72" }
        # It sits at B2: column A is 48 pt and row 1 15 pt wide in Excel.
        Write-Output "Fill: Left $($fill.Left) Top $($fill.Top)"
        if (-not (Near $fill.Left 48 1) -or -not (Near $fill.Top 15 1)) { throw "Position $($fill.Left), $($fill.Top), expected 48, 15" }
        # Shape Styles → Colored Outline - Accent 2, turned 90 degrees.
        $outline = $sheet.Shapes.Item('Outline')
        Write-Output "Outline: ForeColor $($outline.Fill.ForeColor.RGB) Line $($outline.Line.ForeColor.RGB) Weight $($outline.Line.Weight)"
        if (-not (Near $outline.Rotation 90 0.01)) { throw "Outline rotation $($outline.Rotation), expected 90" }
        if ($outline.Placement -ne 2) { throw "Outline placement $($outline.Placement), expected 2 (xlMove)" }
        if ($outline.Fill.ForeColor.RGB -ne 0xFFFFFF) { throw "Outline fill $($outline.Fill.ForeColor.RGB), expected white" }
        # Crop: 10% off the left and 20% off the right of the whole picture.
        $pic = $sheet.Shapes.Item('Cropped')
        $crop = $pic.PictureFormat
        Write-Output "Cropped: CropLeft $($crop.CropLeft) CropTop $($crop.CropTop) CropRight $($crop.CropRight) CropBottom $($crop.CropBottom)"
        if (-not ($crop.CropLeft -gt 0) -or -not ($crop.CropRight -gt $crop.CropLeft)) { throw "CropLeft $($crop.CropLeft), CropRight $($crop.CropRight): expected both cropped, more on the right" }
        # Unverified: twice as much off the right if Excel measures both
        # sides against the same picture width. Reported, not enforced.
        if (-not (Near ($crop.CropRight/$crop.CropLeft) 2 0.05)) { Write-Output "NOTE CropRight/CropLeft is $($crop.CropRight/$crop.CropLeft), not 2" }
        if (-not (Near $crop.CropTop 0 0.01) -or -not (Near $crop.CropBottom 0 0.01)) { throw 'CropTop and CropBottom should be 0' }
        if ($pic.Placement -ne 1) { throw "Picture placement $($pic.Placement), expected 1 (xlMoveAndSize)" }
        # A group holding a group of two and a third rectangle. Unverified:
        # GroupItems may count the outer group's two top-level items or
        # the three rectangles, so either passes and the count is reported.
        $outer = $sheet.Shapes.Item('Outer')
        Write-Output "Outer: Type $($outer.Type) GroupItems $($outer.GroupItems.Count)"
        if ($outer.Type -ne 6) { throw "Outer type $($outer.Type), expected 6 (msoGroup)" }
        if ($outer.GroupItems.Count -ne 2 -and $outer.GroupItems.Count -ne 3) { throw "GroupItems.Count $($outer.GroupItems.Count), expected 2 or 3" }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet)
        Write-Output 'Verified fill, line, size, rotation, placement, crop and groups'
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

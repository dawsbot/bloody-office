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
        if ($book.RepairMode -or $book.Worksheets.Count -ne 1) { throw 'Wrong sheet count or repaired workbook' }
        $sheet = $book.Worksheets.Item('Production')
        if (!$edited -and $file -eq $inputFile) {
            # This picture and shape come from Excel and must survive appending a chart.
            Add-Type -AssemblyName System.Drawing
            $imagePath = Join-Path $dir 'sample.png'
            $bitmap = New-Object System.Drawing.Bitmap 8,8
            $bitmap.SetPixel(2,2,[System.Drawing.Color]::Blue)
            $bitmap.Save($imagePath,[System.Drawing.Imaging.ImageFormat]::Png)
            $bitmap.Dispose()
            $image = $sheet.Shapes.AddPicture($imagePath,0,-1,640,40,40,40)
            $image.Name = 'Artwork'
            $image.AlternativeText = 'Media stays embedded'
            $shape = $sheet.Shapes.AddShape(1,640,100,90,45)
            $shape.Name = 'Marker'
            $shape.TextFrame.Characters().Text = 'Unrelated'
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($shape)
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($image)
        }
        if ($sheet.Shapes.Item('Artwork').AlternativeText -ne 'Media stays embedded' -or $sheet.Shapes.Item('Artwork').Type -ne 13) { throw 'Embedded picture changed' }
        if ($sheet.Shapes.Item('Marker').TextFrame.Characters().Text -ne 'Unrelated') { throw 'Adjacent shape changed' }
        $count = if ($edited) { 2 } else { 1 }
        if ($sheet.ChartObjects().Count -ne $count -or $sheet.Shapes.Count -ne $count+2) { throw 'Unexpected drawing count' }
        for ($i=1;$i -le $count;$i++) {
            $obj = $sheet.ChartObjects($i)
            $first = $obj.Chart.ChartTitle.Text -eq 'Output'
            $address = if (!$first) { 'A9:F20' } elseif ($edited) { 'G3:M15' } else { 'F2:L14' }
            $type = if ($first) { 51 } else { 65 }
            if ($obj.Chart.ChartType -ne $type -or (!$first -and $obj.Chart.ChartTitle.Text -ne 'Trend')) { throw 'Wrong chart type or title' }
            $area = $sheet.Range($address)
            foreach ($name in 'Left','Top','Width','Height') {
                if ([Math]::Abs($obj.$name - $area.$name) -gt 1.5) { throw "Unexpected position $address $name" }
            }
            $series = $obj.Chart.SeriesCollection(1)
            if (($series.Values -join ',') -ne '8,14,9,18' -or $series.Name -ne 'Paris') { throw "Chart $i lost values or label" }
            $sheet.Range('B2').Value2 = 100.0
            $excel.CalculateFull()
            if (($series.Values -join ',') -ne '100,14,9,18') { throw "Chart $i no longer linked" }
            $sheet.Range('B2').Value2 = 8.0
            $excel.CalculateFull()
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($series)
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($area)
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj)
        }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet)
        Write-Output "Verified $count embedded charts, source refresh, existing picture and shape (edited=$edited)"
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,51) }
        $book.Close($false)
        $book = $null
    }
    Write-Output "OUTPUT $([Convert]::ToBase64String([IO.File]::ReadAllBytes($savedFile)))"
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [IO.Directory]::Delete($dir,$true)
}

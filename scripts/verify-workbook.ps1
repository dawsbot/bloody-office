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
        if ($book.RepairMode -or $book.Worksheets.Count -ne 9) { throw "Workbook failed integrity check. Repair $($book.RepairMode), sheets $($book.Worksheets.Count)" }
        $data = $book.Worksheets.Item(1)
        foreach ($anchor in 'CJ1','CL1','CM1','CO1','CP1') {
            if (!$data.Range($anchor).HasSpill) { throw "Expected a dynamic array at $anchor" }
        }
        $arrayCells = @{CJ1=21; CK1=22; CL1=2; CL2=1; CN1=3; CN2=2; CO1=3; CO2=4; CQ1=3; CQ2=6; CR1=14}
        foreach ($key in $arrayCells.Keys) {
            $value = $data.Range($key).Value2
            if ($value -ne $arrayCells[$key]) { throw "Array result at $key was $value" }
        }
        Write-Output 'Verified XLOOKUP, XMATCH, SORT, UNIQUE and FILTER spills'
        foreach ($col in 97,99,101,102,103,107) {
            if (!$data.Cells.Item(1,$col).HasSpill) { throw "Expected spill in column $col" }
        }
        foreach ($check in @(@(2,98,4),@(1,99,99),@(2,100,2),@(3,101,30),@(2,102,7),@(2,104,4),@(1,105,10),@(1,106,10),@(2,108,22))) {
            $cell = $data.Cells.Item($check[0],$check[1])
            if ($cell.Value2 -ne $check[2]) { throw "Unexpected value in $($cell.Address()) $($cell.Text)" }
        }
        if ($data.Cells.Item(1,102).Text -ne '#DIV/0!' -or $data.Cells.Item(1,103).Text -ne '#NUM!') {
            throw 'Expected independent array errors'
        }
        Write-Output 'Verified array branches, math, error handling and reference endpoints'
        if ($data.Cells.Item(1,109).Value2 -ne 'W' -or $data.Cells.Item(1,110).Value2 -ne 'We' -or
            $data.Cells.Item(1,111).Value2 -ne 1 -or $data.Cells.Item(2,112).Value2 -ne 3.5 -or
            $data.Cells.Item(2,113).Text -ne '#NUM!' -or $data.Cells.Item(3,113).Value2 -ne 5 -or
            $data.Cells.Item(1,114).Value2 -ne '1,2;3,4;5,6') { throw 'Text, INDIRECT or statistics check failed' }
        Write-Output 'Verified text, R1C1 and statistics arrays'
        $lambdaResults = @(10,3,4,6,1,6,2,4,6,1,2,1,10)
        for ($j = 0; $j -lt $lambdaResults.Count; $j++) {
            $lambdaCell = $data.Cells.Item(1,75+$j)
            if ($lambdaCell.Value2 -ne $lambdaResults[$j]) { throw "Lambda check $j failed. $($lambdaCell.Formula2) got $($lambdaCell.Text)" }
        }
        if ($data.Cells.Item(3,79).Value2 -ne 6 -or $data.Cells.Item(2,85).Value2 -ne 4 -or
            $data.Cells.Item(2,87).Value2 -ne 50) { throw 'Lambda or grouping spill mismatch' }
        Write-Output 'Verified lambda calls, LET scope, array helpers and grouped totals'
        $pivotValues = @(37,20,17)
        for ($j = 0; $j -lt $pivotValues.Count; $j++) {
            $lookup = $data.Cells.Item(1,72+$j)
            if (!$lookup.HasFormula -or $lookup.Value2 -ne $pivotValues[$j]) { throw "Pivot lookup $($lookup.Formula2) got $($lookup.Text)" }
        }
        Write-Output 'Verified GETPIVOTDATA grand total and regional sales'
        $stats = @((61.0/3),2,4,1)
        for ($j = 0; $j -lt $stats.Count; $j++) {
            $metric = $data.Cells.Item(1,63+$j)
            if (!$metric.HasFormula -or [math]::Abs($metric.Value2-$stats[$j]) -gt 1e-9) { throw "Statistics $($metric.Formula2) got $($metric.Text)" }
        }
        Write-Output 'Verified sample and population variance and standard deviation'
        if (!$data.Range('BO1').HasSpill -or $data.Range('BO2').Value2 -ne 2 -or $data.Range('BP2').Text -ne '#N/A' -or
            $data.Range('BQ1').Value2 -ne 99 -or !$data.Range('BR1').HasSpill -or $data.Range('BR2').Value2 -ne 'c' -or
            $data.Range('BS2').Text -ne '#N/A') { throw 'Jagged array padding or IFNA failed' }
        Write-Output 'Verified HSTACK and TEXTSPLIT spills with error padding'
        $clockCell = $data.Range("BJ1")
        if (!$clockCell.HasFormula -or $clockCell.Text -ne '13:05:09') { throw "Unexpected TIME display $($clockCell.Text)" }
        Write-Output 'Verified formatted TIME formula'
        $orders = $data.ListObjects.Item("Orders")
        if (!$orders.AutoFilter.Filters.Item(1).On -or !$data.Rows.Item(3).Hidden -or $data.Range("BI1").Value2 -ne 20) { throw 'Saved table filter or subtotal' }
        $salesFilter = $orders.AutoFilter.Filters.Item(2)
        # Excel exposes two checked values as an OR pair on some builds.
        $selected = @($salesFilter.Criteria1)
        if ($salesFilter.Operator -eq 2) { $selected += $salesFilter.Criteria2 }
        if (!$salesFilter.On -or $selected.Count -ne 2 -or $selected -notcontains '=12.00' -or $selected -notcontains '=8.00') {
            throw "Unexpected sales filter $selected"
        }
        [void]$orders.Range.AutoFilter(1)
        if ($data.Range("BI1").Value2 -ne 20) { throw 'Multi-select filter expected 20' }
        Write-Output "Verified saved multi-select filter $($selected -join ',')"
        $orders.AutoFilter.ShowAllData()
        $excel.CalculateFullRebuild()
        if ($data.Range("BI1").Value2 -ne 37) { throw 'Show all after reopening' }
        Write-Output 'Verified saved West filter and subtotal 20 -> 37'
        $expected = @('West/East/West','East',2,12,8,1,1,7,'WestEast',6,29,37,37,34)
        $failures = 0
        for ($j=0; $j -lt $expected.Count; $j++) {
            $probe = $data.Cells.Item($j+1,7)
            if (!$probe.HasFormula -or $probe.Value2 -ne $expected[$j]) {
                Write-Output "G$($j+1) $($probe.Formula2) expected $($expected[$j]) got $($probe.Text)"
                $failures++
            }
        }
        if ($failures) { throw "Modern formula failures $failures" }
        Write-Output "Verified $($expected.Count) modern formulas"
        if (!$data.Range('J1').HasSpill -or !$data.Range('M1').HasSpill -or
            $data.Range('K3').Value2 -ne 6 -or $data.Range('M1').Value2 -ne 5 -or
            $data.Range('N3').Value2 -ne 2 -or $data.Range('P1').Value2 -ne 21) {
            throw "Spill failure J1 $($data.Range('J1').Formula2) K3 $($data.Range('K3').Text) M1 $($data.Range('M1').Text) P1 $($data.Range('P1').Text)"
        }
        foreach ($anchor in 'R1','U1','W1','Z1','AC1') {
            if (!$data.Range($anchor).HasSpill) { throw "Missing spill at $anchor $($data.Range($anchor).Formula2)" }
        }
        $outputs = @{R1=3; S2=6; U1=2; U3=6; W1=2; X1=1; Z1=5; AA2=2; AE1=5; AE2=6}
        foreach ($cell in $outputs.Keys) {
            if ($data.Range($cell).Value2 -ne $outputs[$cell]) { throw "Unexpected spill value at $cell $($data.Range($cell).Text)" }
        }
        if (!$data.Range('AG1').HasSpill -or $data.Range('AG2').Value2 -ne 2 -or
            !$data.Range('AG2').Font.Bold -or $data.Range('AI1').Value2 -ne 'preservation') {
            throw 'Nested array or unrelated edits lost'
        }
        Write-Output 'Verified eight spills including an unsupported nested formula and formatted result'
        foreach ($address in 'AX1','AZ1') {
            $cell = $data.Range($address)
            if ($cell.HorizontalAlignment -ne -4108 -or $cell.NumberFormat -ne '0.00' -or $cell.Borders.Item(7).LineStyle -ne 1) {
                throw "Missing disjoint formatting at $address"
            }
        }
        $cleared = $data.Range('AY1')
        if (!$cleared.HasFormula -or $cleared.Value2 -ne 6 -or $cleared.NumberFormat -ne 'General' -or
            $cleared.Borders.Item(8).LineStyle -ne -4142) { throw "Clear Formats $($cleared.Formula2) value $($cleared.Value2) format $($cleared.NumberFormat) top $($cleared.Borders.Item(8).LineStyle)" }
        Write-Output 'Verified disjoint styles and cleared formatting on a live formula'
        if (!$data.Columns.Item(36).Hidden -or $data.Columns.Item(37).Hidden -or !$data.Columns.Item(38).Hidden) {
            throw 'Column visibility mismatch'
        }
        Write-Output 'Verified hidden columns with visible neighbor'
        if (!$data.Rows.Item(19).Hidden -or !$data.Rows.Item(24).Hidden -or $data.Range('AU1').Value2 -ne 60 -or $data.Range('AV1').Value2 -ne 40) {
            throw "SUBTOTAL mismatch $($data.Range('AU1').Text) and $($data.Range('AV1').Text)"
        }
        Write-Output 'Verified hidden rows and nested SUBTOTAL results'
        $totals = @(110,25,8,1,40,8,110,11)
        for ($j=0; $j -lt $totals.Count; $j++) {
            $probe = $data.Cells.Item(1,39+$j)
            if (!$probe.HasFormula -or $probe.Value2 -ne $totals[$j]) { throw "3D reference $($probe.Formula2) got $($probe.Text)" }
        }
        Write-Output 'Verified six 3D aggregates and whole-column totals across four worksheets'
        $pivot = $book.Worksheets.Item(2).PivotTables(1)
        $chart = $book.Worksheets.Item(3).ChartObjects(1).Chart
        $metrics = $book.Worksheets.Item(4)
        $table = $metrics.ListObjects.Item("MetricsTable")
        if (!$metrics.ProtectContents) { throw 'Sheet protection' }
        if ($metrics.Range('R2').Locked) { throw 'Editable input R2' }
        if (!$metrics.Range('S2').Locked -or !$metrics.Range('S2').FormulaHidden -or $metrics.Range('S2').Value2 -ne 6) { throw 'Protected formula S2' }
        if (!$table.ShowTotals) { throw 'Totals row' }
        $style = $table.TableStyle
        if ($style -isnot [string]) { $style = $style.Name }
        if ($style -ne 'TableStyleMedium4') { throw "Table style $style" }
        if ($metrics.Range("C4").Value2 -ne 60 -or $metrics.Range("C5").Value2 -ne 120) { throw 'Calculated column or totals' }
        $structured = @(180,60,180,60,60,17)
        for ($j = 0; $j -lt $structured.Count; $j++) {
            $probe = $metrics.Cells.Item(2+$j,6)
            if (!$probe.HasFormula -or $probe.Value2 -ne $structured[$j]) {
                throw "Structured reference $j failed. $($probe.Formula2) got $($probe.Text)"
            }
        }
        if ($metrics.Range("C4").Formula2 -notmatch 'Units') { throw 'Structured calculated column lost its unit reference' }
        Write-Output 'Verified structured references, current row, absolute range and cross-sheet lookup'
        if ($metrics.Range("E2").Validation.Type -ne 3) { throw 'Dropdown' }
        $validationTypes = @(1,2,4,5,6,7,3)
        for ($j = 0; $j -lt $validationTypes.Count; $j++) {
            $probe = $metrics.Cells.Item(2,7+$j)
            if ($probe.Validation.Type -ne $validationTypes[$j] -or !$probe.Validation.ShowError -or !$probe.Validation.Value) {
                throw "Validation $j failed. $($probe.Validation.Formula1), value $($probe.Text)"
            }
        }
        $quantity = $metrics.Range('G2').Validation
        if (!$quantity.ShowInput -or $quantity.InputTitle -ne 'Quantity' -or $quantity.InputMessage -ne 'Enter 1 to 10 units' -or
            $quantity.ErrorTitle -ne 'Invalid quantity' -or $quantity.ErrorMessage -ne 'Use a whole number' -or
            $quantity.AlertStyle -ne 1 -or $metrics.Range('H2').Validation.AlertStyle -ne 2 -or
            $metrics.Range('I2').Validation.AlertStyle -ne 3) { throw 'Validation prompt or error style lost' }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($quantity)
        Write-Output 'Verified seven validation types, including custom rules and range-backed lists'
        $types = @(3,4,6,2)
        for ($i=0;$i -lt 4;$i++) {
            if ($metrics.Cells.Item(2,$i+1).FormatConditions.Item(1).Type -ne $types[$i]) { throw "Format $i" }
        }
        # Excel exposes RGB as a little-endian OLE color.
        $overlap = $metrics.Range('N2').FormatConditions
        if ($overlap.Count -ne 2) { throw 'Overlapping conditional rules lost' }
        $first = $overlap.Item(1)
        $last = $overlap.Item(2)
        if ($first.Priority -gt $last.Priority) { $first,$last = $last,$first }
        if ($first.Priority -ne 5 -or $last.Priority -ne 6 -or !$first.StopIfTrue -or $last.StopIfTrue) {
            throw "Rule priorities or Stop If True mismatch $($first.Priority), $($last.Priority)"
        }
        if ($metrics.Range('N2').DisplayFormat.Interior.Color -ne 0x61ADFF -or
            $metrics.Range('N3').DisplayFormat.Interior.Color -ne 0x86D037 -or
            $metrics.Range('Q3').DisplayFormat.Interior.Color -ne 0xF3B2DF) {
            throw 'Conditional comparison or formula RGB mismatch'
        }
        $bar = $metrics.Range('O2').FormatConditions.Item(1)
        $scale = $metrics.Range('P2').FormatConditions.Item(1)
        if ($bar.BarColor.Color -ne 0x996633 -or $scale.ColorScaleCriteria.Item(1).FormatColor.Color -ne 0x563412 -or
            $scale.ColorScaleCriteria.Item(2).FormatColor.Color -ne 0xEFCDAB) {
            throw 'Data bar or color scale RGB mismatch'
        }
        Write-Output 'Verified overlapping fills, priority, Stop If True, formula, bar and two-color scale'
        # T2:AA6 cover case-insensitive text, ties at the cutoff and strict averages.
        $patterns = @('10100','01011','00011','11100','00011','11100','00011','11100')
        for ($j = 0; $j -lt $patterns.Count; $j++) {
            $rule = $metrics.Cells.Item(2,20+$j).FormatConditions.Item(1)
            if ($j -ge 2 -and $j -le 5) {
                $rank = if ($j -ge 4) { 40 } else { 2 }
                if ($rule.Rank -ne $rank -or [bool]$rule.Percent -ne ($j -ge 4)) { throw "Rank or percent mismatch in column $(20+$j)" }
            }
            for ($row = 2; $row -le 6; $row++) {
                $probe = $metrics.Cells.Item($row,20+$j)
                $painted = $probe.DisplayFormat.Interior.Color -eq 0xCEEFC6
                if ($painted -ne ($patterns[$j].Substring($row-2,1) -eq '1')) {
                    throw "Conditional rule mismatch $($probe.Address()) got $($probe.DisplayFormat.Interior.Color)"
                }
            }
        }
        Write-Output 'Verified 40 duplicate, unique, top/bottom count and percent, and average display formats'
        $expectedVertical = @(-4160,-4108,-4107)
        $expectedHorizontal = @(-4131,-4108,-4152)
        for ($j = 0; $j -lt 3; $j++) {
            $probe = $metrics.Cells.Item(2,28+$j)
            if (!$probe.WrapText -or $probe.VerticalAlignment -ne $expectedVertical[$j] -or
                $probe.HorizontalAlignment -ne $expectedHorizontal[$j] -or [math]::Abs($probe.RowHeight-90) -gt 1) {
                throw "Alignment mismatch $($probe.Address()) got $($probe.WrapText), $($probe.VerticalAlignment), $($probe.HorizontalAlignment), $($probe.RowHeight)"
            }
        }
        Write-Output 'Verified Wrap Text, row height and vertical and horizontal alignment'
        $box = $metrics.Range('AE3:AG5')
        foreach ($side in @(7,8,10)) {
            if ($box.Borders.Item($side).Weight -ne 4) { throw "Thick outside border mismatch $side" }
        }
        foreach ($side in @(11,12)) {
            if ($box.Borders.Item($side).Weight -ne 2) { throw "Thin inside border mismatch $side" }
        }
        if ($box.Borders.Item(9).LineStyle -ne -4119 -or $metrics.Range('AH3').Borders.Item(9).Weight -ne -4138) {
            throw 'Double or medium bottom border lost'
        }
        Write-Output 'Verified thick outside, thin inside, double bottom and medium bottom borders'
        $styledValues = @(12345.678,1.25,45292,12.3456,0.125,-1234.5,0)
        $styledText = @('1.23E+04','11/4','Monday,January1,2024','12.346','12.5%','$(1,234.50)','-')
        for ($j = 0; $j -lt $styledText.Count; $j++) {
            $probe = $metrics.Cells.Item(7,28+$j)
            if ($probe.Value2 -is [string] -or [math]::Abs($probe.Value2-$styledValues[$j]) -gt 0.0000001 -or
                ($probe.Text -replace '\s','') -ne $styledText[$j]) {
                throw "Number format mismatch $($probe.Address()) got $($probe.Value2), $($probe.Text), $($probe.NumberFormat)"
            }
        }
        Write-Output 'Verified numeric values, scientific, fraction, long date, decimal, percent, accounting and comma styles'
        $multi = $book.Worksheets.Item(5).PivotTables(1)
        if (!$multi.RefreshTable()) { throw 'Multi-value pivot refresh' }
        $fields = $multi.DataFields()
        $bottom = $multi.TableRange2.Rows.Count
        Write-Output "Multi-value PivotTable fields $($fields.Count) function $($fields.Item(1).Function) totals $($multi.TableRange2.Cells.Item($bottom,2).Value2), $($multi.TableRange2.Cells.Item($bottom,3).Value2)"
        if ($fields.Count -ne 2 -or $fields.Item(1).Function -ne -4106) { throw 'Multi-value PivotTable' }
        if ($multi.TableRange2.Cells.Item($bottom,2).Value2 -ne 20 -or $multi.TableRange2.Cells.Item($bottom,3).Value2 -ne 40) { throw 'Multi-value pivot averages' }
        $expected = @(@(4,65),@(5),@(-4169,74,75))
        for ($i=0;$i -lt 4;$i++) {
            $extra = $book.Worksheets.Item(6+$i).ChartObjects(1).Chart
            Write-Output "Chart $i type $($extra.ChartType)"
            if ($i -lt 3 -and $extra.ChartType -notin $expected[$i]) { throw "Chart type $i" }
            if ($i -eq 3 -and ($extra.SeriesCollection().Count -ne 2 -or $extra.SeriesCollection(2).ChartType -notin @(4,65))) { throw "Combo chart" }
        }
        $slicer = $book.SlicerCaches.Item(1)
        if ($slicer.SlicerItems.Count -ne 2 -or $slicer.Slicers.Count -ne 1) { throw 'Slicer' }
        $slicer.SlicerItems.Item("East").Selected = $false
        if ($pivot.TableRange2.Cells.Item(3,2).Value2 -ne 20) { throw 'Slicer filtering' }
        $slicer.ClearManualFilter()
        $data.Activate()
        if ($data.ListObjects.Item("Orders").Range.Address() -ne '$A$1:$B$4') { throw 'Table range' }
        if ($book.Names.Item("Revenue").RefersToRange.Address() -ne '$B$2:$B$4') { throw 'Named range' }
        $header = $data.Range("A1")
        if (!$header.Font.Bold -or $header.HorizontalAlignment -ne -4108 -or $header.Borders.Item(7).LineStyle -ne 1) { throw 'Header formatting' }
        if ($data.Range("B2").NumberFormat -ne '0.00') { throw 'Number format' }
        if ($data.Range("D4").HorizontalAlignment -ne -4108 -or
            $data.Range("AX25").MergeArea.Address() -ne '$AX$25:$AZ$25' -or
            $data.Range("AX26").MergeArea.Address() -ne '$AX$26:$AZ$26' -or
            $data.Range("AX25").Value2 -ne 'January' -or $data.Range("AX26").Value2 -ne 'February') { throw 'Merge Across or Merge and Center' }
        Write-Output 'Verified Merge Across and Merge and Center'
        if ($data.Range("D4").MergeArea.Address() -ne '$D$4:$E$4' -or $data.Range("D4").Value2 -ne 'Summary') { throw 'Merge' }
        $orders = $data.ListObjects.Item("Orders")
        $amounts = $data.Range('B2:B4')
        [void]$orders.Range.AutoFilter(1,'West')
        if ($excel.WorksheetFunction.Subtotal(109,$amounts) -ne 20) { throw 'West filter' }
        [void]$orders.Range.AutoFilter(2,'=8.00')
        if ($excel.WorksheetFunction.Subtotal(109,$amounts) -ne 8) { throw "Intersecting filters got $($excel.WorksheetFunction.Subtotal(109,$amounts)) B4 $($data.Range('B4').Text)" }
        [void]$orders.Range.AutoFilter(2)
        if ($excel.WorksheetFunction.Subtotal(109,$amounts) -ne 20) { throw 'Clearing one filter' }
        $orders.AutoFilter.ShowAllData()
        if ($excel.WorksheetFunction.Subtotal(109,$amounts) -ne 37) { throw 'Clearing all filters' }
        Write-Output 'Verified intersecting column filters and subtotals 37 -> 20 -> 8 -> 20 -> 37'
        $window = $excel.ActiveWindow
        if (!$window.FreezePanes -or $window.SplitRow -ne 1 -or $window.SplitColumn -ne 1) { throw 'Freeze panes' }
        if ($data.Range("B3").FormatConditions.Count -ne 1 -or $data.Range("B3").DisplayFormat.Interior.Color -ne 13551615) { throw 'Conditional format' }
        if ($chart.ChartType -ne 57 -or $chart.SeriesCollection(1).Points().Count -ne 3) { throw 'Chart' }
        foreach ($amount in 12,20,12) {
            if ($data.Range("B2").Value2 -ne $amount) { $data.Range("B2").Value2 = "$amount" }
            $excel.CalculateFull()
            if (!$pivot.RefreshTable()) { throw 'Refresh failed' }
            $total = $amount + 25
            if ($pivot.TableRange2.Cells.Item(4,2).Value2 -ne $total) { throw "Pivot total expected $total" }
            $values = $chart.SeriesCollection(1).Values
            if (($values -join ',') -ne "$amount,17,8") { throw "Chart values $values" }
            foreach ($address in 'D1','D2') {
                $cell = $data.Range($address)
                if (!$cell.HasFormula -or $cell.Value2 -ne $total) { throw "Formula $address expected $total" }
            }
            if (($data.Range("B2").DisplayFormat.Interior.Color -eq 13551615) -ne ($amount -gt 15)) { throw 'Conditional recalculation' }
        }
        Write-Output "Verified ranges, formatting, formulas, slicer, charts and PivotTables (37 -> 45 -> 37)"
        [void]$orders.Range.AutoFilter(1,'West')
        [void]$orders.Range.AutoFilter(2,@('12.00','8.00'),7)
        if ($file -eq $inputFile) { $book.SaveAs($savedFile,51) }
        $book.Close($false)
        $book = $null
    }
    Write-Output "OUTPUT $([Convert]::ToBase64String([IO.File]::ReadAllBytes($savedFile)))"
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    foreach ($obj in @($probe,$slicer,$fields,$extra,$multi,$table,$metrics,$cell,$header,$window,$chart,$pivot,$data,$excel)) {
        if ($obj) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [IO.Directory]::Delete($dir,$true)
}

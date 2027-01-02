$ErrorActionPreference = 'Stop'
# Opens the workbook the "Excel Data Model round trip" test writes: Sales
# (RegionID, Amount) and Regions (RegionID, Region) tables, the relationship
# Sales[RegionID] -> Regions[RegionID] and a PivotTable of Region by Sum of
# Amount on the last sheet. Sheets has no VertiPaq writer, so it saves no
# xl/model/item.data: the model goes to workbook.xml under Sheets' own
# extension and the PivotTable is a regular cache of the merged rows.
# Excel must open it without repair. The script reports
# Workbook.Model.ModelTables.Count and ModelRelationships (Excel is expected
# to show an empty model), reads the PivotTable's values and compares them
# with Sheets' totals (East 125, West 80, North 75, (blank) 8, Grand Total
# 288), then saves a copy for Sheets to read back. Not yet run.
$dir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
[void][IO.Directory]::CreateDirectory($dir)
$inputFile = Join-Path $dir 'input.xlsx'
$savedFile = Join-Path $dir 'saved.xlsx'
$excel = $null
$book = $null
$expected = @{ 'East' = 125; 'West' = 80; 'North' = 75; '(blank)' = 8 }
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
        if ($book.RepairMode) { throw 'Excel repaired the Data Model workbook' }
        try {
            $model = $book.Model
            Write-Output "ModelTables $($model.ModelTables.Count), ModelRelationships $($model.ModelRelationships.Count)"
            for ($i = 1; $i -le $model.ModelRelationships.Count; $i++) {
                $r = $model.ModelRelationships.Item($i)
                Write-Output "Relationship $($r.ForeignKeyColumn.Name) -> $($r.PrimaryKeyColumn.Name) active $($r.Active)"
            }
        } catch { Write-Output "KNOWN: Workbook.Model is not available: $($_.Exception.Message)" }
        $sheet = $book.Worksheets.Item($book.Worksheets.Count)
        if ($sheet.PivotTables().Count -lt 1) { throw 'The PivotTable is missing' }
        $pivot = $sheet.PivotTables(1)
        Write-Output "PivotTable $($pivot.Name) OLAP $($pivot.PivotCache().OLAP)"
        $grand = 0
        # GETPIVOTDATA through Evaluate gives #REF! here, so read the laid-out rows instead.
        $shown = @{}
        $table = $pivot.TableRange1
        for ($row = 1; $row -le $table.Rows.Count; $row++) { $shown[[string]$table.Cells.Item($row,1).Text] = $table.Cells.Item($row,2).Value2 }
        foreach ($region in $expected.Keys) {
            $value = $shown[$region]
            Write-Output "$region $value"
            if ($value -ne $expected[$region]) { throw "Excel shows $value for $region, Sheets $($expected[$region])" }
        }
        $grand = $shown['Grand Total']
        Write-Output "Grand Total $grand"
        if ($grand -ne 288) { throw "Excel shows a grand total of $grand, Sheets 288" }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($pivot)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet)
        Write-Output "Verified $([IO.Path]::GetFileName($file))"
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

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


    function Test-Merges($tab,$spec) {
        foreach ($entry in $spec.Split(',')) {
            $pair=$entry.Split('=')
            $first=$pair[0].Split(':')[0]
            $cell=$tab.Range($first)
            $address=$cell.MergeArea.Address().Replace('$','')
            $text=if ($pair[1] -eq '-') { '' } else { $pair[1] }
            if (!$cell.MergeCells -or $address -ne $pair[0] -or [string]$cell.Value2 -ne $text) {
                throw "$($tab.Name) merge $entry got $address with $($cell.Value2)"
            }
        }
    }

    function Test-Style($tab,$ref,$blank) {
        $cell=$tab.Range($ref)
        if (!$cell.Font.Bold -or !$cell.Font.Italic -or $cell.Interior.Color -ne 65535 -or
            $cell.NumberFormat -ne '0.00' -or $cell.HorizontalAlignment -ne -4108 -or !$cell.WrapText -or $cell.Locked) {
            throw "$($tab.Name) $ref lost formatting"
        }
        if ($blank -and $null -ne $cell.Value2) { throw "$($tab.Name) $ref unexpected inherited value" }
        if (!$blank -and $cell.Value2 -ne 17) { throw "$($tab.Name) $ref incorrect value" }
        # Excel exposes the adjoining cell's shared edge in the COM
        # Borders collection, even though the new cell has no border XML.
        $shared=if ($ref -eq 'C11' -or $ref -eq 'C10') { 7 } else { 8 }
        foreach ($side in 7,8,9,10) {
            $lineStyle=if ($blank -and $side -ne $shared) { -4142 } else { 1 }
            if ($cell.Borders.Item($side).LineStyle -ne $lineStyle) {
                throw "$($tab.Name) $ref edge $side expected $lineStyle got $($cell.Borders.Item($side).LineStyle)"
            }
        }
    }

    $book=$excel.Workbooks.Open($inputFile,0,$false)
    $sheet=$book.Worksheets.Item('Reference')
    $tab=$book.Worksheets.Item('Data')
    Test-Merges $tab 'B3:E6=B3:D5,H3:H6=G3:G5,B9:E9=B8:D8'
    foreach ($ref in 'K3','B11') { Test-Style $tab $ref $false }
    foreach ($ref in 'K4','C11') { Test-Style $tab $ref $true }
    $book.SaveAs($savedFile,51)
    $case=0
    foreach ($action in 'insertRow','removeRow','insertCol','removeCol') {
        foreach ($line in 1,2,3,4,5,6) {
            $case++
            $tab=$book.Worksheets.Add()
            $tab.Name="Case$case"
            foreach ($ref in 'B3:D5','G3:G5','B8:D8') {
                $target=$tab.Range($ref)
                $target.Merge()
                $target.Cells.Item(1,1).Value2=$ref
            }
            foreach ($ref in 'J3','B10') {
                $cell=$tab.Range($ref)
                $cell.Value2=17.0
                $cell.Font.Bold=$true
                $cell.Font.Italic=$true
                $cell.Interior.Color=65535
                $cell.NumberFormat='0.00'
                $cell.HorizontalAlignment=-4108
                $cell.WrapText=$true
                $cell.Locked=$false
                foreach ($side in 7,8,9,10) { $cell.Borders.Item($side).LineStyle=1 }
            }
            if ($action -eq 'insertRow') { [void]$tab.Rows.Item($line).Insert() }
            if ($action -eq 'removeRow') { [void]$tab.Rows.Item($line).Delete() }
            if ($action -eq 'insertCol') { [void]$tab.Columns.Item($line).Insert() }
            if ($action -eq 'removeCol') { [void]$tab.Columns.Item($line).Delete() }
            $fields=([string]$sheet.Cells.Item($case,2).Value2).Split("`t")
            if ($fields[0] -ne $action -or [int]$fields[1] -ne $line) { throw "Missing case $case" }
            Test-Merges $tab $fields[2]
            foreach ($ref in $fields[3].Split(',')) { Test-Style $tab $ref $false }
            if ($fields[4] -ne '-') { Test-Style $tab $fields[4] $true }
        }
    }
    Write-Output "Verified imported merges, inserted formatting and $case independent structural edits"
    $book.Close($false)
    $book=$null
    Write-Output "OUTPUT $([Convert]::ToBase64String([IO.File]::ReadAllBytes($savedFile)))"
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    foreach ($obj in @($tab,$sheet,$excel)) {
        if ($obj) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [IO.Directory]::Delete($dir,$true)
}

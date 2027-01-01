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


    $book=$excel.Workbooks.Open($inputFile,0,$false)
    if ($book.RepairMode) { throw 'Repaired workbook' }
    if (!$edited) {
        function Set-Defaults($target) {
            $target.Font.Bold=$true
            $target.Interior.Color=65535
            $target.Locked=$false
            $target.FormulaHidden=$true
            $target.NumberFormat='0.00'
        }
        foreach ($axis in 'Rows','Columns') {
            foreach ($native in $false,$true) {
                $tab=$book.Worksheets.Add()
                $tab.Name="$axis$native"
                if ($axis -eq 'Rows') {
                    Set-Defaults $tab.Rows.Item(2)
                    Set-Defaults $tab.Rows.Item(6)
                    $tab.Range('3:4').Font.Italic=$true
                    $override=$tab.Range('B2')
                    $tab.Range('C2').Value2=12.0
                } else {
                    Set-Defaults $tab.Columns.Item(2)
                    Set-Defaults $tab.Columns.Item(6)
                    $tab.Range('C:D').Font.Italic=$true
                    $override=$tab.Range('B10')
                    $tab.Range('B11').Value2=12.0
                }
                $override.Locked=$true
                $override.FormulaHidden=$false
                $override.Value2=17.0
                if ($native) {
                    if ($axis -eq 'Rows') {
                        [void]$tab.Rows.Item(1).Insert()
                        [void]$tab.Rows.Item(4).Insert()
                        [void]$tab.Rows.Item(6).Delete()
                    } else {
                        [void]$tab.Columns.Item(1).Insert()
                        [void]$tab.Columns.Item(4).Insert()
                        [void]$tab.Columns.Item(6).Delete()
                    }
                }
            }
        }
    }
    function Test-DefaultCell($tab,$ref,$kind) {
        $cell=$tab.Range($ref)
        $bold=$kind -eq 'open' -or $kind -eq 'exception'
        if ($cell.Font.Bold -ne $bold -or $cell.Font.Italic -ne ($kind -eq 'italic') -or
            $cell.Locked -ne ($kind -ne 'open') -or $cell.FormulaHidden -ne ($kind -eq 'open') -or
            ($bold -and ($cell.Interior.Color -ne 65535 -or $cell.NumberFormat -ne '0.00'))) {
            throw "$($tab.Name) $ref expected $kind got bold=$($cell.Font.Bold), italic=$($cell.Font.Italic), locked=$($cell.Locked), hidden=$($cell.FormulaHidden)"
        }
    }
    foreach ($axis in 'Rows','Columns') {
        foreach ($native in $true,$false) {
            $tab=$book.Worksheets.Item("$axis$native")
            $post=$native -or $edited
            $expected=if ($post) { 'base','base','open','open','italic','base','open','base' }
                      else { 'base','open','italic','italic','base','open','base','base' }
            for ($j=0;$j -lt 8;$j++) {
                $sample=if ($axis -eq 'Rows') { "XFD$($j+1)" } else { "$([char](65+$j))1048576" }
                Test-DefaultCell $tab $sample $expected[$j]
            }
            $special=if ($axis -eq 'Rows') { if ($post) { 'B3' } else { 'B2' } } else { if ($post) { 'C10' } else { 'B10' } }
            Test-DefaultCell $tab $special 'exception'
            if ($tab.Range($special).Value2 -ne 17) { throw "Lost $special value" }
            if ($post) {
                $insert=if ($axis -eq 'Rows') { 'B4' } else { 'D10' }
                Test-DefaultCell $tab $insert 'exception'
                if ($null -ne $tab.Range($insert).Value2) { throw "Unexpected $insert value" }
            }
        }
    }
    Write-Output "Verified whole-row and whole-column styles, locked exceptions, hidden formulas and worksheet edges edited=$edited"
    $sheet=$book.Worksheets.Item(1)
    $book.SaveAs($savedFile,51)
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

$ErrorActionPreference = 'Stop'
# Runs a macro Sheets' recorder wrote in desktop Excel and compares the
# workbook it leaves with the state Sheets recorded. scripts/verify-recorder.sh
# defines $module (the recorded .bas text) and $expected (the state text from
# the Blood test "Excel recorder round trip") before this script. To run it
# by hand on the lab desktop:
#   $module = Get-Content -Raw Recorder.bas; $expected = Get-Content -Raw expected.txt; . .\verify-recorder.ps1
# It starts its own hidden Excel, adds the module to a new one-sheet
# workbook through VBProject (Trust access to the VBA project object model
# must be on), runs the Sub with Application.Run, writes Excel's state in the
# same format and prints every difference. Only that Excel is closed.
Add-Type -Namespace RecorderLab -Name Win -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'
$invariant = [Globalization.CultureInfo]::InvariantCulture

function Format-Size($x) { ([double]$x).ToString('0.##',$invariant) }

# Excel colours are BGR longs; the state writes RRGGBB.
function Format-Rgb($bgr) {
    $v = [int64]$bgr
    '{0:X2}{1:X2}{2:X2}' -f ($v -band 255),(($v -shr 8) -band 255),(($v -shr 16) -band 255)
}

function Get-Letter([int]$c) {
    $s = ''
    while ($c -gt 0) { $m = [int](($c - 1) % 26); $s = [string][char](65 + $m) + $s; $c = [int][math]::Floor(($c - 1) / 26) }
    $s
}

# 0 none, 1 thin or hairline, 2 medium, 3 thick, 4 double.
function Get-EdgeWeight($cell,[int]$index) {
    $border = $cell.Borders.Item($index)
    $style = [int]$border.LineStyle
    if ($style -eq -4142) { return 0 }
    if ($style -eq -4119) { return 4 }
    switch ([int]$border.Weight) { (-4138) { return 2 } 4 { return 3 } default { return 1 } }
}

function Get-CellFields($sheet,$edges,[int]$row,[int]$col,$normal) {
    $cell = $sheet.Cells.Item($row,$col)
    $fields = @()
    $value = $cell.Value2
    if ($null -ne $value) {
        if ($value -is [string]) { $fields += "value=$value" }
        elseif ($value -is [bool]) { $fields += "value=$(if ($value) { 'TRUE' } else { 'FALSE' })" }
        elseif ($value -is [int]) { $fields += "value=$($cell.Text)" }
        else { $fields += "value=$(([double]$value).ToString('G15',$invariant))" }
    }
    if ($cell.HasFormula) { $fields += "formula=$($cell.Formula)" }
    $font = $cell.Font
    if ($font.Bold -eq $true) { $fields += 'bold=1' }
    if ($font.Italic -eq $true) { $fields += 'italic=1' }
    if ([int]$font.Underline -ne -4142) { $fields += 'underline=1' }
    if ($font.Strikethrough -eq $true) { $fields += 'strike=1' }
    if ($font.Name -ne $normal.Name) { $fields += "font=$($font.Name)" }
    if ([double]$font.Size -ne [double]$normal.Size) { $fields += "size=$(Format-Size $font.Size)" }
    # Automatic and the Normal style's own text colour both count as default.
    if ([int]$font.ColorIndex -ne -4105 -and [double]$font.Color -ne [double]$normal.Color) { $fields += "color=$(Format-Rgb $font.Color)" }
    if ([int]$cell.Interior.ColorIndex -ne -4142) { $fields += "fill=$(Format-Rgb $cell.Interior.Color)" }
    if ($cell.NumberFormat -ne 'General') { $fields += "format=$($cell.NumberFormat)" }
    switch ([int]$cell.HorizontalAlignment) { (-4131) { $fields += 'align=left' } (-4108) { $fields += 'align=center' } (-4152) { $fields += 'align=right' } }
    # An edge shared by two cells counts for both, as in the Sheets state.
    $e = $edges
    $left = $e["$row,$col,7"]; if ($col -gt 1) { $left = [math]::Max($left,$e["$row,$($col-1),10"]) }
    $top = $e["$row,$col,8"]; if ($row -gt 1) { $top = [math]::Max($top,$e["$($row-1),$col,9"]) }
    $right = [math]::Max($e["$row,$col,10"],$e["$row,$($col+1),7"])
    $bottom = [math]::Max($e["$row,$col,9"],$e["$($row+1),$col,8"])
    if ($left + $top + $right + $bottom -gt 0) { $fields += "border=$left$top$right$bottom" }
    $fields
}

function Get-State($excel,$book,[int]$rows,[int]$cols,[string]$area) {
    $lines = New-Object Collections.Generic.List[string]
    $lines.Add("active`t$($excel.ActiveSheet.Name)`t$($excel.Selection.Address($false,$false))")
    $normal = $book.Styles.Item('Normal').Font
    for ($i = 1; $i -le $book.Worksheets.Count; $i++) { $lines.Add("sheet`t$i`t$($book.Worksheets.Item($i).Name)`t$area") }
    foreach ($sheet in @($book.Worksheets)) {
        $name = $sheet.Name
        for ($c = 1; $c -le $cols; $c++) {
            $w = $sheet.Columns.Item($c).ColumnWidth
            if ([double]$w -ne [double]$sheet.StandardWidth) { $lines.Add("width`t$name`t$(Get-Letter $c)`t$(Format-Size $w)") }
        }
        $edges = @{}
        for ($r = 1; $r -le $rows + 1; $r++) {
            for ($c = 1; $c -le $cols + 1; $c++) {
                $cell = $sheet.Cells.Item($r,$c)
                foreach ($index in 7,8,9,10) { $edges["$r,$c,$index"] = Get-EdgeWeight $cell $index }
            }
        }
        for ($r = 1; $r -le $rows; $r++) {
            # A hidden row reads as 0 pt; the hidden line below covers it.
            if ($sheet.Rows.Item($r).Hidden) { continue }
            $h = $sheet.Rows.Item($r).RowHeight
            # Excel grows a row to its font's natural height when a value is typed;
            # that height is not a recorded RowHeight.
            if ([double]$h -eq [double]$sheet.StandardHeight -or [double]$h -eq [double]$script:typedHeight) { continue }
            # Excel also grows a row by up to a point to fit a thick or double
            # top or bottom edge. Sheets keeps the standard height (known gap).
            $heavy = $false
            for ($c = 1; $c -le $cols; $c++) {
                $top = $edges["$r,$c,8"]; if ($r -gt 1) { $top = [math]::Max($top,$edges["$($r-1),$c,9"]) }
                $bottom = [math]::Max($edges["$r,$c,9"],$edges["$($r+1),$c,8"])
                if ($top -ge 3 -or $bottom -ge 3) { $heavy = $true }
            }
            if ($heavy -and [double]$h - [double]$sheet.StandardHeight -le 1) { $script:known += "KNOWN $name row $r is $(Format-Size $h) pt in Excel: thick or double border autofit"; continue }
            $lines.Add("height`t$name`t$r`t$(Format-Size $h)")
        }
        # Merged areas, the worksheet filter's range and the rows it hides.
        # Cells a merge covers are left out, as in the Sheets state.
        $covered = @{}
        for ($r = 1; $r -le $rows; $r++) {
            for ($c = 1; $c -le $cols; $c++) {
                $cell = $sheet.Cells.Item($r,$c)
                if (-not $cell.MergeCells) { continue }
                $m = $cell.MergeArea
                if ($m.Row -eq $r -and $m.Column -eq $c) { $lines.Add("merge`t$name`t$($m.Address($false,$false))") }
                else { $covered["$r,$c"] = $true }
            }
        }
        if ($sheet.AutoFilterMode) { $lines.Add("filter`t$name`t$($sheet.AutoFilter.Range.Address($false,$false))") }
        for ($r = 1; $r -le $rows; $r++) { if ($sheet.Rows.Item($r).Hidden) { $lines.Add("hidden`t$name`t$r") } }
        for ($r = 1; $r -le $rows; $r++) {
            for ($c = 1; $c -le $cols; $c++) {
                if ($covered.Contains("$r,$c")) { continue }
                $fields = @(Get-CellFields $sheet $edges $r $c $normal)
                if ($fields.Count) { $lines.Add("cell`t$name`t$(Get-Letter $c)$r`t$($fields -join "`t")") }
            }
        }
    }
    $lines
}

# The key of a state line: its kind, sheet and address.
function Get-Key([string]$line) {
    $parts = $line -split "`t"
    if ($parts[0] -eq 'active') { return 'active' }
    if ($parts[0] -eq 'sheet') { return "sheet`t$($parts[1])" }
    ($parts[0..([math]::Min(2,$parts.Count-1))]) -join "`t"
}

function Get-Fields([string]$line) {
    $map = [ordered]@{}
    foreach ($part in ($line -split "`t" | Select-Object -Skip 3)) {
        $at = $part.IndexOf('=')
        if ($at -gt 0) { $map[$part.Substring(0,$at)] = $part.Substring($at+1) }
    }
    $map
}

$excel = $null
$book = $null
$excelPid = 0
$bad = 0
try {
    $want = @($expected -split "`r?`n" | Where-Object { $_ -ne '' })
    $sheetLine = $want | Where-Object { $_ -like "sheet`t*" } | Select-Object -First 1
    if (-not $sheetLine) { throw 'The expected state has no sheet line' }
    $area = ($sheetLine -split "`t")[3]
    if ($area -notmatch '^A1:([A-Z]+)(\d+)$') { throw "Expected state covers $area; only ranges from A1 are supported" }
    $rows = [int]$Matches[2]
    $cols = 0
    foreach ($ch in $Matches[1].ToCharArray()) { $cols = $cols * 26 + ([int]$ch - 64) }
    $code = (@($module -split "`r?`n" | Where-Object { $_ -notmatch '^Attribute VB_' }) -join "`r`n")
    if ($code -notmatch '(?m)^Sub (\w+)\(\)') { throw 'The recorded module has no Sub' }
    $macro = $Matches[1]

    $excel = New-Object -ComObject Excel.Application
    $id = [uint32]0
    [void][RecorderLab.Win]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd,[ref]$id)
    $excelPid = $id
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    Write-Output "Excel $($excel.Version) build $($excel.Build)"
    # xlWBATWorksheet: one worksheet, without changing SheetsInNewWorkbook.
    $probe = $excel.Workbooks.Add(-4167)
    $probe.Worksheets.Item(1).Range('A1').Value2 = 'x'
    $script:typedHeight = $probe.Worksheets.Item(1).Rows.Item(1).RowHeight
    $probe.Close($false)
    Write-Output "Standard row height after typing: $script:typedHeight"
    $script:known = @()
    $book = $excel.Workbooks.Add(-4167)
    if (-not $book.VBProject) { throw 'No VBProject on the new workbook; turn on Trust access to the VBA project object model' }
    $book.VBProject.VBComponents.Add(1).CodeModule.AddFromString($code)
    [void]$book.Worksheets.Item(1).Activate()
    [void]$book.Worksheets.Item(1).Range('A1').Select()
    try {
        # A one-sheet book from Add(-4167) is named like its sheet, so run the bare name.
        [void]$excel.Run($macro)
    } catch {
        $inner = $_.Exception.InnerException
        throw "Excel could not run ${macro}: $(if ($inner) { $inner.Message } else { $_.Exception.Message })"
    }
    $excel.Calculate()
    Write-Output "Ran $macro"
    $got = @(Get-State $excel $book $rows $cols $area)
    foreach ($line in $got) { Write-Output "STATE $line" }

    $expectedLines = [ordered]@{}
    foreach ($line in $want) { $expectedLines[(Get-Key $line)] = $line }
    $excelLines = [ordered]@{}
    foreach ($line in $got) { $excelLines[(Get-Key $line)] = $line }
    foreach ($key in $expectedLines.Keys) {
        $line = $expectedLines[$key]
        if (-not $excelLines.Contains($key)) { Write-Output "MISMATCH only in Sheets: $line"; $bad++; continue }
        $other = $excelLines[$key]
        if ($other -eq $line) { continue }
        $bad++
        if ($key -like "cell`t*") {
            $a = Get-Fields $line
            $b = Get-Fields $other
            $names = @($a.Keys) + @($b.Keys | Where-Object { -not $a.Contains($_) })
            foreach ($n in $names) {
                if ($a[$n] -ne $b[$n]) { Write-Output "MISMATCH $($key -replace "`t",' ') ${n}: Sheets '$($a[$n])' Excel '$($b[$n])'" }
            }
        } else {
            Write-Output "MISMATCH Sheets: $line"
            Write-Output "         Excel:  $other"
        }
    }
    foreach ($key in $excelLines.Keys) {
        if (-not $expectedLines.Contains($key)) { Write-Output "MISMATCH only in Excel: $($excelLines[$key])"; $bad++ }
    }
    foreach ($k in $script:known) { Write-Output $k }
    if ($bad) { Write-Output "RECORDER DIFFERENCES $bad" }
    else { Write-Output "RECORDER MATCH $($want.Count) lines" }
} finally {
    if ($book) { try { $book.Close($false) } catch { } }
    if ($excel) {
        try { $excel.Quit() } catch { }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
    $book = $null
    $excel = $null
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    if ($excelPid) {
        $p = Get-Process -Id $excelPid -ErrorAction SilentlyContinue
        if ($p -and -not $p.WaitForExit(20000)) { Write-Output "Warning: the Excel this script started (PID $excelPid) is still running" }
    }
}
if ($bad) { exit 1 }

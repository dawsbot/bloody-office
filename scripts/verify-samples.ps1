$ErrorActionPreference = 'Stop'
$excel = $null
$book = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    foreach ($name in $files) {
        $path = Join-Path $HOME $name
        $saved = "$path.saved.xlsx"
        try {
            foreach ($file in $path,$saved) {
                $book = $excel.Workbooks.Open($file,0,$true)
                Start-Sleep -Milliseconds 500
                $tab = $book.Worksheets.Item('Sheets verification')
                [void]$tab.Calculate()
                if ($book.RepairMode -or $tab.Range('A1').Value2 -ne 42) { throw "Verification cell mismatch" }
                if ($file -eq $path) {
                    $count = $book.Worksheets.Count
                    $book.SaveAs($saved,51)
                } elseif ($book.Worksheets.Count -ne $count) { throw 'Sheet count mismatch' }
                $book.Close($false)
                $book = $null
            }
            Write-Output "PASS $name $count"
        } catch {
            Write-Output "FAIL $name $($_.Exception.Message)"
            if ($book) { $book.Close($false) }
            $book = $null
        } finally {
            Remove-Item -LiteralPath $saved -ErrorAction SilentlyContinue
        }
    }
} finally {
    if ($excel) { $excel.Quit() }
    foreach ($obj in @($tab,$excel)) {
        if ($obj) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
    }
}

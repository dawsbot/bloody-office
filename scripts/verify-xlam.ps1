$ErrorActionPreference = 'Stop'
# The add-in's file name is what Application.Run and the add-in list use, so
# the file keeps a fixed name inside a fresh temporary folder.
$dir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
[void][IO.Directory]::CreateDirectory($dir)
$inputFile = Join-Path $dir 'SheetsProbe.xlam'
$savedFile = Join-Path $dir 'SheetsProbeSaved.xlam'
$excel = $null
$addin = $null
$book = $null
try {
    [IO.File]::WriteAllBytes($inputFile,[Convert]::FromBase64String($payload))
    # Only this hidden Excel, started here, is ever quit.
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    # msoAutomationSecurityLow: the add-in's VBA must run for its worksheet
    # function to answer. The file is the one the Sheets probe test just
    # wrote from fixed source in this repository, opened from a new temporary
    # folder in an Excel nothing else uses, so enabling its code is safe. The
    # other runners force macros off (3) because their files hold no code.
    $excel.AutomationSecurity = 1
    # Workbook_Open and other events stay off; the add-in has none.
    $excel.EnableEvents = $false
    Write-Output "Excel $($excel.Version) build $($excel.Build)"
    $addin = $excel.Workbooks.Open($inputFile,0,$true)
    Write-Output "Opened $([IO.Path]::GetFileName($inputFile))"
    if (-not $addin.IsAddin) { throw 'Workbook.IsAddin is False for the Sheets .xlam' }
    if ($addin.FileFormat -ne 55) { throw "FileFormat $($addin.FileFormat), expected 55 (xlOpenXMLAddIn)" }
    # Reading the project needs "Trust access to the VBA project object
    # model", which the lab has enabled.
    $modules = @($addin.VBProject.VBComponents | ForEach-Object { $_.Name })
    Write-Output "Modules $($modules -join ', ')"
    if ($modules -notcontains 'SheetsProbe') { throw 'The SheetsProbe module is missing' }
    if ($addin.Worksheets(1).Range('A1').Value2 -ne 'rate') { throw 'The add-in sheet lost its cells' }
    $run = $excel.Run("'SheetsProbe.xlam'!SheetsDouble",21)
    Write-Output "Application.Run SheetsDouble(21) = $run"
    if ($run -ne 42) { throw "SheetsDouble(21) returned $run through Application.Run" }
    $book = $excel.Workbooks.Add()
    $cell = $book.Worksheets(1).Range('A1')
    $cell.Formula = '=SheetsDouble(21)+SheetsRate()'
    $excel.CalculateFull()
    Write-Output "New workbook A1 $($cell.Formula) = $($cell.Value2)"
    if ($cell.Value2 -ne 42.25) { throw "A1 is $($cell.Value2), expected 42.25" }
    $book.Close($false)
    $book = $null
    Write-Output 'Verified the add-in opens as an add-in and its functions work in another workbook'
    $addin.SaveCopyAs($savedFile)
    $addin.Close($false)
    $addin = $null
    Write-Output "OUTPUT $([Convert]::ToBase64String([IO.File]::ReadAllBytes($savedFile)))"
} finally {
    if ($book) { $book.Close($false) }
    if ($addin) { $addin.Close($false) }
    if ($excel) {
        $excel.Quit()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [IO.Directory]::Delete($dir,$true)
}

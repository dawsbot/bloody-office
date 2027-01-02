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
    $book = $excel.Workbooks.Open($inputFile,0,$false)
    if ($book.RepairMode) { throw 'Workbook integrity failure' }
    $maps = $book.XmlMaps
    Write-Output "XmlMaps $($maps.Count)"
    if ($maps.Count -ne 1) { throw 'Map count' }
    $map = $maps.Item(1)
    Write-Output "Name $($map.Name) Root $($map.RootElementName) AdjustColumnWidth $($map.AdjustColumnWidth) PreserveNumberFormatting $($map.PreserveNumberFormatting) AppendOnImport $($map.AppendOnImport) PreserveColumnFilter $($map.PreserveColumnFilter) ShowImportExportValidationErrors $($map.ShowImportExportValidationErrors)"
    if ($map.Name -ne 'Orders map' -or $map.RootElementName -ne 'Orders') { throw 'Map name' }
    if ($map.AdjustColumnWidth -or $map.PreserveNumberFormatting -or $map.AppendOnImport -or !$map.PreserveColumnFilter -or $map.ShowImportExportValidationErrors) { throw 'Map properties' }
    $sheet = $book.Worksheets.Item('Orders')
    $customer = $sheet.Range('B1').XPath
    $placed = $sheet.Range('B2').XPath
    Write-Output "B1 $($customer.Value) B2 $($placed.Value)"
    if ($customer.Value -ne '/Orders/Customer' -or $placed.Value -ne '/Orders/Placed') { throw 'Single cell XPath' }
    if ($sheet.Range('B1').Value2 -ne 'Contoso') { throw 'Mapped cell value' }
    $table = $sheet.ListObjects.Item(1)
    $paths = @()
    foreach ($column in $table.ListColumns) { $paths += $column.XPath.Value }
    Write-Output "Table $($table.Name) $($table.Range.Address(0,0)) $($paths -join ' ')"
    if (($paths -join ' ') -ne '/Orders/Order/@rush /Orders/Order/ID /Orders/Order/Item /Orders/Order/Qty') { throw 'Column XPath' }
    if ($table.Range.Address(0,0) -ne 'A4:D6') { throw 'Table range' }
    Write-Output "IsExportable $($map.IsExportable)"
    $exported = ''
    $result = $map.ExportXml([ref]$exported)
    Write-Output "ExportXml $result $exported"
    if ($result -ne 0 -or !$exported.Contains('<Item>Nuts &amp; washers</Item>')) { throw 'ExportXml' }
    $data = '<Orders><Customer>Fabrikam</Customer><Placed>2026-04-02</Placed><Order><ID>3</ID><Item>Screws</Item><Qty>7</Qty></Order></Orders>'
    $result = $map.ImportXml($data,$true)
    Write-Output "ImportXml $result B1 $($sheet.Range('B1').Value2) $($table.Range.Address(0,0))"
    if ($result -ne 0 -or $sheet.Range('B1').Value2 -ne 'Fabrikam' -or $sheet.Range('C5').Value2 -ne 'Screws') { throw 'ImportXml' }
    $book.SaveAs($savedFile,51)
    $book.Close($false)
    $book = $null
    Write-Output "OUTPUT $([Convert]::ToBase64String([IO.File]::ReadAllBytes($savedFile)))"
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    foreach ($obj in @($customer,$placed,$table,$sheet,$map,$maps,$excel)) {
        if ($obj) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [IO.Directory]::Delete($dir,$true)
}

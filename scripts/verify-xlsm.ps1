# Runs inside `& { ... }` from scripts/verify-xlsm.py, which defines $mode
# ('create' or 'check') and, for checks, $payloads (file name -> base64).
# Everything happens in a fresh temporary folder that is always removed.
$ErrorActionPreference = 'Stop'
# Excel records the save folder (absPath) in the workbook. Create the
# checked-in fixture under the shared Public folder so no account name is kept.
$base = if ($mode -eq 'create') { $env:PUBLIC } else { $env:TEMP }
$dir = Join-Path $base ([guid]::NewGuid().ToString())
[void][IO.Directory]::CreateDirectory($dir)
$excel = $null
$book = $null

$moduleSource = @'
Option Explicit

Public Function Answer() As Long
    Answer = 42
End Function

Public Function CountTo(ByVal n As Long) As Long
    Dim c As New Counter
    Dim i As Long
    For i = 1 To n
        c.Increment
    Next i
    CountTo = c.Value
End Function
'@
$classSource = @'
Option Explicit
Private total As Long

Public Sub Increment()
    total = total + 1
End Sub

Public Property Get Value() As Long
    Value = total
End Property
'@
$sheetSource = @'
Public Function SheetAnswer() As String
    SheetAnswer = Me.CodeName & ":" & Me.Range("A1").Value
End Function
'@
$bookSource = @'
Public Function BookAnswer() As String
    BookAnswer = Me.CodeName & " " & Me.Worksheets.Count
End Function
'@

function Set-Code($component, $text) {
    $code = $component.CodeModule
    if ($code.CountOfLines -gt 0) { $code.DeleteLines(1, $code.CountOfLines) }
    $code.AddFromString($text)
}

function Get-Code($book, $name) {
    $code = $book.VBProject.VBComponents.Item($name).CodeModule
    if ($code.CountOfLines -eq 0) { return '' }
    return ($code.Lines(1, $code.CountOfLines) -replace "`r`n", "`n").TrimEnd("`n")
}

function Expect($label, $actual, $expected) {
    if ($actual -ne $expected) { throw "$label was '$actual', expected '$expected'" }
}

function Invoke-Document($target, $name) {
    return [System.__ComObject].InvokeMember($name, [Reflection.BindingFlags]::InvokeMethod, $null, $target, $null)
}

function Open-Checked($file) {
    $logs = @(Get-ChildItem -LiteralPath $env:TEMP -Filter 'error*.xml' -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
    $opened = $excel.Workbooks.Open($file, 0, $true)
    $fresh = @(Get-ChildItem -LiteralPath $env:TEMP -Filter 'error*.xml' -ErrorAction SilentlyContinue | Where-Object { $logs -notcontains $_.FullName })
    if ($fresh.Count -gt 0) { throw "Excel repaired $([IO.Path]::GetFileName($file)): $([IO.File]::ReadAllText($fresh[0].FullName))" }
    if ($opened.Windows.Item(1).Caption -match 'Repaired') { throw "Excel repaired $([IO.Path]::GetFileName($file))" }
    return $opened
}

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    # msoAutomationSecurityLow, for the fixture this script wrote itself.
    $excel.AutomationSecurity = 1
    Write-Output "Excel $($excel.Version) build $($excel.Build)"
    if ($mode -eq 'create') {
        $book = $excel.Workbooks.Add()
        while ($book.Worksheets.Count -gt 1) { $book.Worksheets.Item($book.Worksheets.Count).Delete() }
        $project = $book.VBProject
        $module = $project.VBComponents.Add(1)
        $module.Name = 'Module1'
        Set-Code $module $moduleSource
        $class = $project.VBComponents.Add(2)
        $class.Name = 'Counter'
        Set-Code $class $classSource
        $form = $project.VBComponents.Add(3)
        $form.Name = 'Picker'
        Set-Code $project.VBComponents.Item($book.Worksheets.Item(1).CodeName) $sheetSource
        Set-Code $project.VBComponents.Item($book.CodeName) $bookSource
        # Open VBE references keep Excel running after Quit.
        foreach ($ref in $form, $class, $module, $project) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($ref) }
        $form = $null
        $class = $null
        $module = $null
        $project = $null
        $book.Worksheets.Item(1).Range('A1').Value2 = 'Fixture'
        $book.Worksheets.Item(1).Range('B1').Formula = '=LEN(A1)'
        # Leave author and last-modified-by out of docProps/core.xml.
        $book.RemovePersonalInformation = $true
        $file = Join-Path $dir 'Fixture.xlsm'
        $book.SaveAs($file, 52)
        $book.Close($false)
        $book = $null
        Write-Output "FIXTURE $([Convert]::ToBase64String([IO.File]::ReadAllBytes($file)))"
    } else {
        foreach ($name in 'saved.xlsm', 'edited.xlsm', 'plain.xlsx') {
            $file = Join-Path $dir $name
            [IO.File]::WriteAllBytes($file, [Convert]::FromBase64String($payloads[$name]))
            $book = Open-Checked $file
            $sheet = $book.Worksheets.Item(1)
            Expect "$name A1" $sheet.Range('A1').Value2 'Fixture'
            Expect "$name A5" $sheet.Range('A5').Value2 'Saved by Sheets'
            Expect "$name added tab" $book.Worksheets.Item(2).Range('A1').Value2 'New tab'
            if ($name -eq 'plain.xlsx') {
                Expect "$name HasVBProject" $book.HasVBProject $false
                Write-Output "Verified $name opens without repair and without a VBA project"
            } else {
                Expect "$name HasVBProject" $book.HasVBProject $true
                $prefix = "'$($book.Name)'!"
                $components = @($book.VBProject.VBComponents | ForEach-Object { "$($_.Name):$($_.Type)" }) -join ','
                foreach ($part in 'Module1:1', 'Counter:2', 'Picker:3', 'Sheet1:100', 'ThisWorkbook:100') {
                    if (($components -split ',') -notcontains $part) { throw "$name is missing component $part ($components)" }
                }
                Expect "$name Sheet1" (Get-Code $book 'Sheet1') ($sheetSource -replace "`r`n", "`n").TrimEnd("`n")
                Expect "$name Counter" (Get-Code $book 'Counter') ($classSource -replace "`r`n", "`n").TrimEnd("`n")
                # Application.Run returns nothing from document modules. Call
                # them through the bound Worksheet and Workbook objects instead.
                Expect "$name sheet macro" (Invoke-Document $sheet 'SheetAnswer') 'Sheet1:Fixture'
                Expect "$name workbook macro" (Invoke-Document $book 'BookAnswer') 'ThisWorkbook 2'
                if ($name -eq 'saved.xlsm') {
                    Expect "$name Module1" (Get-Code $book 'Module1') ($moduleSource -replace "`r`n", "`n").TrimEnd("`n")
                    Expect "$name Answer" $excel.Run("${prefix}Module1.Answer") 42
                    Expect "$name CountTo" $excel.Run("${prefix}Module1.CountTo", 3) 3
                } else {
                    $code = Get-Code $book 'Module1'
                    $accents = "5 $([char]0x20AC) at the caf$([char]233)"
                    if ($code -notmatch 'Answer = 43' -or !$code.Contains($accents) -or $code -match 'Attribute VB_Name') { throw "Unexpected edited source: $code" }
                    Expect "$name Answer" $excel.Run("${prefix}Module1.Answer") 43
                    Expect "$name Edited" $excel.Run("${prefix}Module1.Edited") "rebuilt by Sheets $([char]233)"
                    Expect "$name CountTo" $excel.Run("${prefix}Module1.CountTo", 4) 4
                }
                Write-Output "Verified $name opens without repair, keeps its modules and runs its macros"
            }
            $book.Close($false)
            $book = $null
        }
        # Files Sheets wrote after edits in its Visual Basic view.
        foreach ($name in 'added.xlsm', 'removed.xlsm', 'fresh.xlsm') {
            if (-not $payloads.ContainsKey($name)) { continue }
            $file = Join-Path $dir $name
            [IO.File]::WriteAllBytes($file, [Convert]::FromBase64String($payloads[$name]))
            $book = Open-Checked $file
            Expect "$name HasVBProject" $book.HasVBProject $true
            $prefix = "'$($book.Name)'!"
            $components = @($book.VBProject.VBComponents | ForEach-Object { "$($_.Name):$($_.Type)" })
            $sheet = $book.Worksheets.Item(1)
            if ($name -eq 'fresh.xlsm') {
                $expected = 'ThisWorkbook:100', 'Sheet1:100', 'Sheet2:100', 'Class1:2', 'Module1:1'
                $absent = @()
                Expect "$name A1" $sheet.Range('A1').Value2 'Fresh'
                Expect "$name sheet code name" $sheet.CodeName 'Sheet1'
                Expect "$name Answer" $excel.Run("${prefix}Module1.Answer") 42
                Expect "$name UseClass" $excel.Run("${prefix}Module1.UseClass") 2
                Expect "$name sheet macro" (Invoke-Document $sheet 'SheetAnswer') 'Sheet1:Fresh'
                Expect "$name workbook macro" (Invoke-Document $book 'BookAnswer') 'ThisWorkbook 2'
            } else {
                Expect "$name A5" $sheet.Range('A5').Value2 'Saved by Sheets'
                Expect "$name Answer" $excel.Run("${prefix}Module1.Answer") 44
                Expect "$name CountTo" $excel.Run("${prefix}Module1.CountTo", 3) 3
                Expect "$name sheet macro" (Invoke-Document $sheet 'SheetAnswer') 'Sheet1:Fixture'
                if ($name -eq 'added.xlsm') {
                    $expected = 'ThisWorkbook:100', 'Sheet1:100', 'Module1:1', 'Counter:2', 'Picker:3', 'Extra:1', 'Tally:2'
                    $absent = @()
                    Expect "$name Triple" $excel.Run("${prefix}Extra.Triple", 5) 15
                    Expect "$name Tallied" $excel.Run("${prefix}Extra.Tallied", 4) 8
                } else {
                    $expected = 'ThisWorkbook:100', 'Sheet1:100', 'Module1:1', 'Counter:2', 'Picker:3', 'Renamed:1'
                    $absent = 'Extra', 'Tally'
                    Expect "$name Triple" $excel.Run("${prefix}Renamed.Triple", 5) 150
                }
            }
            foreach ($part in $expected) {
                if ($components -notcontains $part) { throw "$name is missing component $part ($($components -join ','))" }
            }
            Expect "$name component count" $components.Count $expected.Count
            foreach ($gone in $absent) {
                if (@($components | Where-Object { $_.StartsWith("${gone}:") }).Count -gt 0) { throw "$name still has $gone" }
            }
            Write-Output "Verified $name opens without repair, lists $($components -join ',') and runs its macros"
            $book.Close($false)
            $book = $null
        }
        Write-Output 'XLSM VERIFIED'
    }
} finally {
    if ($book) { $book.Close($false) }
    $book = $null
    $sheet = $null
    if ($excel) {
        $excel.Quit()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
        $excel = $null
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [GC]::Collect()
    if (Test-Path -LiteralPath $dir) { Remove-Item -LiteralPath $dir -Recurse -Force }
}

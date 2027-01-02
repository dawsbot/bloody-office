$ErrorActionPreference = 'Stop'
$xl = New-Object -ComObject Excel.Application
try {
    $xl.DisplayAlerts = $false
    $xl.ScreenUpdating = $false
    $xl.EnableEvents = $false
    "Excel $($xl.Version) build $($xl.Build)"
    foreach ($case in (Get-ChildItem cases -Directory)) {
        $book = $xl.Workbooks.Add()
        try {
            foreach ($file in (Get-ChildItem $case.FullName | Where-Object Extension -in '.cls','.bas')) {
                $type = if ($file.Extension -eq '.cls') {2} else {1}
                $component = $book.VBProject.VBComponents.Add($type)
                $component.Name = $file.BaseName
                $code = (Get-Content $file.FullName | Where-Object {$_ -notmatch '^(Attribute |VERSION |BEGIN$|  MultiUse|END$)'}) -join "`r`n"
                $component.CodeModule.AddFromString($code)
            }
            $expected = [double](Get-Content "$($case.FullName)/expected.txt")
            $target = "'$($book.Name)'!Work.T"
            $watch = New-Object System.Diagnostics.Stopwatch
            for ($i=0; $i -lt 11; $i++) {
                $watch.Restart()
                $answer = $xl.Run($target)
                $watch.Stop()
                if ($answer -ne $expected) {throw "wrong answer $answer"}
                if ($i -ge 2) {"$($case.Name) $($watch.Elapsed.TotalMilliseconds)"}
            }
        } catch { "$($case.Name) failed $($_.Exception.Message)" }
        finally { $book.Close($false) }
    }
} finally { $xl.Quit() }

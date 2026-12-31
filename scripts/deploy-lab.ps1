# Run in the signed-in lab desktop with the staged executable and its expected SHA256.
param([Parameter(Mandatory)][string]$Candidate, [Parameter(Mandatory)][string]$Digest)
$ErrorActionPreference = 'Stop'
$dir = Join-Path $HOME 'BloodyOfficeBench'
$target = Join-Path $dir 'Sheets.exe'
if ((Get-FileHash -LiteralPath $Candidate).Hash -ne $Digest) { throw 'Unexpected candidate hash' }
$check = Start-Process $Candidate -ArgumentList '--verify-ribbon' -PassThru
if (!$check.WaitForExit(30000) -or $check.ExitCode -ne 0) { throw 'Ribbon verification failed' }
function Get-LabSheets {
    Get-Process -Name Sheets -ErrorAction SilentlyContinue | Where-Object {
        $_.SessionId -eq (Get-Process -Id $PID).SessionId -and $_.Path.StartsWith("$dir\", [StringComparison]::OrdinalIgnoreCase)
    }
}
$old = @(Get-LabSheets)
foreach ($app in $old) {
    if (!$app.MainWindowTitle -or $app.MainWindowTitle.StartsWith('*')) {
        throw "Check for unsaved work in Sheets PID $($app.Id)"
    }
}
foreach ($app in $old) {
    if (!$app.CloseMainWindow() -or !$app.WaitForExit(10000)) { throw "Sheets PID $($app.Id) did not close" }
}
if (Test-Path $target) {
    [IO.File]::Replace($Candidate, $target, "$target.previous")
} else {
    Move-Item -LiteralPath $Candidate -Destination $target
}
$new = Start-Process $target -PassThru
Start-Sleep -Seconds 3
$new.Refresh()
if ($new.HasExited -or !$new.MainWindowHandle -or !$new.Responding -or @(Get-LabSheets).Count -ne 1) {
    throw 'Expected one responsive Sheets window'
}
"Closed $($old.Count) old copies. Running PID $($new.Id) SHA256 $((Get-FileHash $target).Hash)"

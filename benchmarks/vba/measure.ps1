# Run in the isolated lab folder, after building all runners.
$ErrorActionPreference = "Stop"
$env:DOTNET_CLI_HOME = "$PWD/home"
$env:DOTNET_CLI_TELEMETRY_OPTOUT = "1"
New-Item -ItemType Directory -Path samples -Force | Out-Null
cmd /c "Bench.exe 2> samples/sheets.txt"
if ($LASTEXITCODE) { throw "Sheets exited with $LASTEXITCODE" }
"Sheets completed"
& ./excel.ps1 | Set-Content samples/excel.txt -Encoding UTF8
"Excel completed"
./sdk/dotnet.exe run --no-build --project harness -c Release | Set-Content samples/ng.txt -Encoding UTF8
"vba-ng completed"
$env:DOTNET_ROOT = "$PWD/net11"
foreach ($case in (Get-ChildItem cases -Directory)) {
    ./rdc.exe bench $case.FullName -e Compiled -r 9 -f BenchRun | Set-Content "samples/rd-$($case.Name).txt" -Encoding UTF8
    "RD-VBA $($case.Name) completed"
}
& C:/Progra~1/LibreOffice/program/python.exe calc.py | Set-Content samples/calc.txt -Encoding UTF8
"LibreOffice completed"

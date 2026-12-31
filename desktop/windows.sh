#!/bin/sh
set -eu
out=dist/BloodyOffice-Windows
sdk=build/webview/build/native
mkdir -p "$out"
if ! test -f build/webview.zip; then
    curl -fsSL https://api.nuget.org/v3-flatcontainer/microsoft.web.webview2/1.0.2903.40/microsoft.web.webview2.1.0.2903.40.nupkg -o build/webview.zip
fi
echo "ef128016dd1e51c59178c827ed5b8aa3322c57afa8675d930f8109505542ad74  build/webview.zip" | shasum -a 256 -c -
unzip -oq build/webview.zip -d build/webview
.tools/ziglang/zig cc -target x86_64-windows-gnu -O2 -s -Wl,--subsystem,windows -Idesktop -I"$sdk/include" desktop/win32.c "$sdk/x64/WebView2Loader.dll.lib" -luser32 -lshlwapi -lshell32 -lole32 -luuid -o "$out/Sheets.exe"
cp "$sdk/x64/WebView2Loader.dll" build/webview/LICENSE.txt build/webview/NOTICE.txt dist/Sheets.html dist/ThirdPartyNotices.txt "$out/"
(cd dist && zip -qr BloodyOffice-Windows-x64.zip BloodyOffice-Windows)

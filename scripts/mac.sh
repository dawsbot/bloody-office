#!/bin/sh
set -eu
bundle="dist/Sheets.app/Contents"
mkdir -p "$bundle/MacOS"
cat > "$bundle/Info.plist" <<'PLIST'
<?xml version="1.0" encoding="UTF-8"?>
<plist version="1.0"><dict>
<key>CFBundleExecutable</key><string>BloodySheets</string>
<key>CFBundleName</key><string>Sheets</string>
<key>CFBundleIdentifier</key><string>com.bloodyoffice.sheets.desktop</string>
<key>CFBundleVersion</key><string>2</string>
<key>CFBundleShortVersionString</key><string>0.2.0</string>
<key>CFBundlePackageType</key><string>APPL</string>
<key>NSHighResolutionCapable</key><true/>
</dict></plist>
PLIST
blood build -o "$bundle/MacOS/BloodySheets"
codesign -fs - "dist/Sheets.app"
ditto -c -k --keepParent dist/Sheets.app dist/Sheets-macOS-arm64.zip

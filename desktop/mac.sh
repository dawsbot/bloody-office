#!/bin/sh
set -eu
bundle="dist/Bloody Office Sheets.app/Contents"
mkdir -p "$bundle/MacOS" "$bundle/Resources"
cp dist/Sheets.html dist/ThirdPartyNotices.txt "$bundle/Resources/"
cat > "$bundle/Info.plist" <<'PLIST'
<?xml version="1.0" encoding="UTF-8"?>
<plist version="1.0"><dict>
<key>CFBundleExecutable</key><string>Sheets</string>
<key>CFBundleName</key><string>Bloody Office Sheets</string>
<key>CFBundleIdentifier</key><string>com.bloodyoffice.sheets</string>
<key>CFBundleVersion</key><string>1</string>
<key>CFBundleShortVersionString</key><string>0.1.0</string>
<key>CFBundlePackageType</key><string>APPL</string>
<key>NSHighResolutionCapable</key><true/>
</dict></plist>
PLIST
swiftc -target arm64-apple-macosx15.0 -O desktop/main.swift -o "$bundle/MacOS/Sheets"
codesign -fs - "$bundle/.."

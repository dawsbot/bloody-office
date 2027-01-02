#!/bin/sh
set -eu
bundle="dist/Sheets.app/Contents"
mkdir -p "$bundle/MacOS" "$bundle/Resources"
cp assets/THIRD_PARTY_NOTICES.txt "$bundle/Resources/"
cp assets/Sheets.icns "$bundle/Resources/"
cat > "$bundle/Info.plist" <<'PLIST'
<?xml version="1.0" encoding="UTF-8"?>
<plist version="1.0"><dict>
<key>CFBundleExecutable</key><string>BloodySheets</string>
<key>CFBundleName</key><string>Sheets</string>
<key>CFBundleIconFile</key><string>Sheets.icns</string>
<key>CFBundleIdentifier</key><string>com.bloodyoffice.sheets.desktop</string>
<key>CFBundleVersion</key><string>115</string>
<key>CFBundleShortVersionString</key><string>0.2.113</string>
<key>CFBundlePackageType</key><string>APPL</string>
<key>CFBundleDocumentTypes</key><array>
<dict>
<key>CFBundleTypeName</key><string>Office Open XML spreadsheet</string>
<key>CFBundleTypeRole</key><string>Editor</string>
<key>LSHandlerRank</key><string>Alternate</string>
<key>LSItemContentTypes</key><array><string>org.openxmlformats.spreadsheetml.sheet</string></array>
<key>CFBundleTypeExtensions</key><array><string>xlsx</string></array>
</dict>
<dict>
<key>CFBundleTypeName</key><string>Macro-enabled spreadsheet</string>
<key>CFBundleTypeRole</key><string>Editor</string>
<key>LSHandlerRank</key><string>Alternate</string>
<key>CFBundleTypeExtensions</key><array><string>xlsm</string></array>
</dict>
<dict>
<key>CFBundleTypeName</key><string>OpenDocument spreadsheet</string>
<key>CFBundleTypeRole</key><string>Editor</string>
<key>LSHandlerRank</key><string>Alternate</string>
<key>LSItemContentTypes</key><array><string>org.oasis-open.opendocument.spreadsheet</string></array>
<key>CFBundleTypeExtensions</key><array><string>ods</string></array>
</dict>
<dict>
<key>CFBundleTypeName</key><string>Delimited text</string>
<key>CFBundleTypeRole</key><string>Editor</string>
<key>LSHandlerRank</key><string>Alternate</string>
<key>LSItemContentTypes</key><array><string>public.comma-separated-values-text</string><string>public.tab-separated-values-text</string></array>
<key>CFBundleTypeExtensions</key><array><string>csv</string><string>tsv</string></array>
</dict>
</array>
<key>NSHighResolutionCapable</key><true/>
</dict></plist>
PLIST
BLOOD_CC="$PWD/scripts/mac-link.sh" blood build -o "$bundle/MacOS/BloodySheets"
plutil -lint "$bundle/Info.plist"
nm -g "$bundle/MacOS/BloodySheets" | rg -q " T _sheets_open_file$"
codesign -fs - "dist/Sheets.app"
ditto -c -k --keepParent dist/Sheets.app dist/Sheets-macOS-arm64.zip

#!/bin/sh
# Regenerate the checked-in native icons on macOS with ImageMagick.
set -eu
cd "$(dirname "$0")/.."
tmp=$(mktemp -d)
trap 'rm -rf "$tmp"' EXIT
setdir="$tmp/Sheets.iconset"
mkdir "$setdir"
magick -background none assets/Sheets.svg -depth 8 "PNG32:$tmp/master.png"
for size in 16 32 128 256 512; do
    magick "$tmp/master.png" -resize "$size" "PNG32:$setdir/icon_${size}x${size}.png"
    magick "$tmp/master.png" -resize "$((size * 2))" "PNG32:$setdir/icon_${size}x${size}@2x.png"
done
iconutil -c icns "$setdir" -o assets/Sheets.icns
magick "$tmp/master.png" -define icon:auto-resize=256,128,64,48,32,24,16 "$tmp/Sheets.ico"

# Blood's IR export emits its own version resource but omits package icons.
# Package each ICO frame as RT_ICON and index them with RT_GROUP_ICON.
python3 - "$tmp/Sheets.ico" > assets/Sheets.res <<'PY'
import struct
import sys
from pathlib import Path

def resource(kind, index, data):
    header = struct.pack("<IIHHHHIHHII", len(data), 32, 0xffff, kind,
                         0xffff, index, 0, 0x1030 if kind else 0, 0, 0, 0)
    sys.stdout.buffer.write(header + data + bytes(-len(data) % 4))

ico = Path(sys.argv[1]).read_bytes()
resource(0, 0, b"")
group = ico[:6]
for i in range(int.from_bytes(ico[4:6], "little")):
    entry = 6 + 16 * i
    size, offset = struct.unpack_from("<II", ico, entry + 8)
    resource(3, i + 1, ico[offset:offset + size])
    group += ico[entry:entry + 12] + struct.pack("<H", i + 1)
resource(14, 1, group)
PY

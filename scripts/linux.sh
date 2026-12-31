#!/bin/sh
set -eu
root=$(mktemp -d build/nlin.XXXXXX)
blood build --target linux-x64 --emit ir -o "$root"
shader="$root/native/p0000/linux/shaders_wgsl"
if rg -q "^#embed" "$shader.h"; then
  { head -n 4 "$shader.h"; od -An -v -tu1 "$root/native/p0000/linux/shaders.wgsl.inc" | awk '{for(i=1;i<=NF;i++)printf "%s,", $i; print ""}'; tail -n +6 "$shader.h"; } > "$shader.tmp"
  mv "$shader.tmp" "$shader.h"
fi
flags=$(sed -n 's/^cflags: //p' "$root/MANIFEST.txt")
export flags
fd -g '*.ll' "$root" -d 1 -x sh -c 'clang $flags -c "$1" -o "$1.obj"' _ {}
fd -g '*.obj' "$root" > "$root/objs.rsp"
sed -n 's/^native-src: \([^ ]*\).*/\1/p' "$root/MANIFEST.txt" | sed "s|^|$root/|" >> "$root/objs.rsp"
if ! test -f build/wgpu.zip; then
 curl -fsSL https://github.com/gfx-rs/wgpu-native/releases/download/v29.0.1.1/wgpu-linux-x86_64-release.zip -o build/wgpu.zip
fi
echo '95a4d90c071005a98d03eab348beaa6b07e16eb00d1dcdb9f8348f75eb97ec5a  build/wgpu.zip' | shasum -a 256 -c -
unzip -oq build/wgpu.zip -d build/wgpu
docker build --platform linux/amd64 -t bloody-build - < scripts/Dockerfile
mkdir -p dist/Sheets-linux
cp assets/Sheets.svg dist/Sheets-linux/
cp build/wgpu/lib/libwgpu_native.so dist/Sheets-linux/
docker run --rm --platform linux/amd64 -v "$PWD/build:/build" -v "$PWD/dist/Sheets-linux:/out" -w / bloody-build clang -std=c2x -O2 -march=x86-64-v3 -fuse-ld=lld -Ibuild/wgpu/include -I/usr/include/freetype2 -I/usr/include/harfbuzz -I/usr/include/dbus-1.0 -I/usr/lib/x86_64-linux-gnu/dbus-1.0/include @"$root/objs.rsp" -L/out '-Wl,-rpath,$ORIGIN' -lwgpu_native -lwayland-client -lxkbcommon -lxcb -lxcb-randr -lharfbuzz -lfontconfig -lfreetype -ldbus-1 -lpthread -lm -ldl -s -o /out/Sheets
COPYFILE_DISABLE=1 tar -czf dist/Sheets-linux-x64.tar.gz -C dist Sheets-linux

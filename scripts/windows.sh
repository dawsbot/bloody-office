#!/bin/sh
set -eu
zig="$PWD/.tools/ziglang/zig"
root=$(mktemp -d build/nwin.XXXXXX)
blood build --target windows-x64 --emit ir -o "$root"
flags=$(sed -n 's/^cflags: //p' "$root/MANIFEST.txt")
export flags
fd -g '*.ll' "$root" -d 1 -x sh -c 'clang $flags -c "$1" -o "$1.obj"' _ {}
export zig
fd -g '*.c' "$root/native" -x sh -c '"$zig" cc -target x86_64-windows-gnu -O2 -std=c23 -fms-extensions -DWIN32_LEAN_AND_MEAN -DNOMINMAX -DUNICODE -D_UNICODE -DCOBJMACROS -c "$1" -o "$1.obj"' _ {}
"$zig" dlltool -m i386:x86-64 -d .tools/ziglang/lib/libc/mingw/lib-common/api-ms-win-core-synch-l1-2-0.def -l "$root/sync.lib"
echo 'int _fltused = 0;' > "$root/msvc.c"
fd -g '*.obj' "$root" > "$root/objs.rsp"
"$zig" cc -target x86_64-windows-gnu -O2 -s -Wl,--subsystem,windows -o dist/Sheets.exe @"$root/objs.rsp" "$root/msvc.c" "$root/sync.lib" "$root/blood0.res" assets/Sheets.res -lbcrypt -lws2_32 -ld3d12 -ldxgi -ldwrite -ldcomp -ldwmapi -limm32 -lole32 -loleaut32 -ldxguid -luser32 -lgdi32 -luuid -lshell32 -lcomdlg32 -lshlwapi

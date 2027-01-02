#!/bin/sh
# Cross-compile a console runner using the Windows toolchain from scripts/windows.sh.
set -eu
cd "$(dirname "$0")/../.."
here=$PWD
tools=${SHEETS_TOOLS:-"$PWD/.tools"}
test -x "$tools/ziglang/zig"
mkdir -p build
tmp=$(mktemp -d "$PWD/build/vba-win.XXXXXX")
cp -R src package.blood package.lock "$tmp"
cp benchmarks/vba/run.blood.in "$tmp/src/bench_entry.blood"
sed '/^pub fn main()/,/^}/d' src/main.blood > "$tmp/src/main.blood"
sed -e 's/blood build --target/blood build --release --target/' \
    -e 's/-Wl,--subsystem,windows //' -e 's@assets/Sheets.res@@' scripts/windows.sh > "$tmp/windows.sh"
cd "$tmp"
ln -s "$tools" .tools
mkdir build dist
blood check
sh windows.sh
cp dist/Sheets.exe "$here/build/Bench.exe"

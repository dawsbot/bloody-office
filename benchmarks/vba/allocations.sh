#!/bin/sh
# Separate from timing so counter reads never enter the performance gate.
set -eu
cd "$(dirname "$0")/../.."
source_root=${1:-$PWD}
tmp=$(mktemp -d)
trap 'rm -rf "$tmp"' EXIT
cp -R "$source_root/src" "$source_root/package.blood" "$source_root/package.lock" "$tmp/"
sed '/^pub fn main()/,/^}/d' "$source_root/src/main.blood" > "$tmp/src/main.blood"
sed -e 's/0\.\.11/0..3/' \
    -e 's/let start = std.perf.now_ns()/let start = std.perf.heap_allocs()/' \
    -e 's/let ns = std.perf.now_ns()-start/let ns = std.perf.heap_allocs()-start/' \
    -e 's/^                    break/                    return 1/' \
    benchmarks/vba/run.blood.in > "$tmp/src/bench_entry.blood"
(cd "$tmp" && blood build --release -o "$tmp/bench")
cd benchmarks/vba
python3 prepare.py
"$tmp/bench"
